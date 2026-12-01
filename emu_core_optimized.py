"""emu_core.py ― api.rail.re の充当履歴から「運用」を組み立てて保存・Excel出力する(GUIなしの中核部分)

使い方(コマンドライン):
    python emu_core.py C7004                  # 運用を表示
    python emu_core.py C7004 --save           # 表示して保存
    python emu_core.py --export out.xlsx      # 保存済みをExcelに出力
    python emu_core.py --vehicle CRH1A-1015   # 車両の日別の運用履歴
"""
from __future__ import annotations

import argparse
import copy
import datetime as dt
import json
import os
import re
import sqlite3
import struct
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from collections import Counter, defaultdict

API_BASE = "https://api.rail.re"
# 発車表。{kid} に駅ID(32桁)が入る。駅IDは発車表の hash に載っている
# stationroute = その駅に発着する全列車(始発駅・終着駅・着時刻つき)。cn7extdeparture = その駅を出る列車だけ
STATIONROUTE_URL_TEMPLATE = "http://cnrail.geogv.org/api/stationroute/{kid}?locale=jajp"
DEPARTURE_URL_TEMPLATE = "http://cnrail.geogv.org/api/cn7extdeparture/{kid}?locale=jajp"
DEFAULT_KID = "4bd95f58a8d643968576c31bbb72184d"   # 深圳
DEPARTURE_URL = DEPARTURE_URL_TEMPLATE.format(kid=DEFAULT_KID)
ROUTE_URL_TEMPLATE = "http://cnrail.geogv.org/api/route/{route}?locale=jajp"      # route = CN%2FC9108 のように符号化
SEARCH_URL_TEMPLATE = "http://cnrail.geogv.org/api/search?keyword={kw}"
POI_URL_TEMPLATE = "http://cnrail.geogv.org/api/poi/{kid}?locale=jajp"           # 駅の情報(路線・隣駅)。駅IDで引く
FEATURE_URL_TEMPLATE = "http://cnrail.geogv.org/api/feature/{eid}?locale=jajp"   # 路線の情報(駅の一覧)。路線IDで引く

CUTOFF_HOURS = 3      # 03:00より前の記録は前日の運用日として扱う(深夜にまたがる運用用)
EST_MIN_DAYS = 3      # この日数以上調べて、1日しか出ない列車は「推定」にする
WEEK = "月火水木金土日"
TYPE_NAMES = {"C": "城際", "G": "高速", "D": "動車", "Z": "直特", "T": "特快", "K": "快速", "S": "市域", "Y": "旅游"}


def train_type(train: str) -> str:
    """列車番号の頭の英字(C・G・Dなど)。数字だけの列車は「普」。"""
    m = re.match(r"[A-Za-z]+", train or "")
    return m.group(0).upper() if m else "普"


def train_type_name(train: str) -> str:
    t = train_type(train)
    return f"{t} {TYPE_NAMES.get(t, '普速' if t == '普' else '')}".strip()


# ----------------------------------------------------------------- 基本部品
class ApiError(Exception):
    pass


class NotFound(ApiError):
    pass


class NoVehicleRecord(ApiError):
    """列車の充当は分かるが、車両側にその日の記録がない。"""

    def __init__(self, msg, detail=None):
        super().__init__(msg)
        self.detail = detail or []


def http_json(url: str, timeout: int = 20):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 emu-diagram-tool",
                                               "Accept": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            return json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        if e.code == 404:
            raise NotFound(url)
        raise ApiError(f"HTTP {e.code}: {url}")
    except (urllib.error.URLError, TimeoutError, OSError) as e:
        raise ApiError(f"通信エラー: {e}")
    except ValueError:
        raise ApiError(f"JSONを読めません: {url}")


def decode_so(s: str):
    """cnrail.geogv.org の応答が文字列のときの復号。サイトのJS(モジュール6185の so)と同じ。
    先頭の1文字の番号 = 鍵の長さ n、続く n 文字 = 鍵。残りの各文字から、鍵の文字を順に繰り返し引く。
    JSは UTF-16 のコード単位で処理するので、ここでもコード単位で処理する。"""
    b = s.encode("utf-16-le", "surrogatepass")
    u = struct.unpack("<%dH" % (len(b) // 2), b)
    if not u or u[0] == 0 or len(u) < 1 + u[0]:
        raise ValueError("符号化された文字列の形式が違います")
    n = u[0]
    key, body = u[1:1 + n], u[1 + n:]
    out = [(c - key[i % n]) & 0xFFFF for i, c in enumerate(body)]
    return json.loads(struct.pack("<%dH" % len(out), *out).decode("utf-16-le", "surrogatepass"))


def maybe_decode(data):
    """応答が文字列なら復号する(サイトと同じ扱い)。"""
    if isinstance(data, str):
        try:
            return decode_so(data)
        except (ValueError, struct.error) as e:
            raise ApiError(f"応答の復号に失敗しました: {e}")
    return data


def service_day(d: dt.datetime) -> dt.date:
    return (d - dt.timedelta(hours=CUTOFF_HOURS)).date()


def minutes_of_day(d: dt.datetime) -> int:
    day = service_day(d)
    return int((d - dt.datetime.combine(day, dt.time())).total_seconds() // 60)


def hm_to_min(s: str) -> int:
    h, m = s.split(":")
    return int(h) * 60 + int(m)


def hhmm(m: int) -> str:
    return f"{m // 60:02d}:{m % 60:02d}"


def china_today() -> dt.date:
    return service_day(dt.datetime.utcnow() + dt.timedelta(hours=8))


def emu_label(no: str) -> str:
    """CRH1A1011 -> CRH1A-1011"""
    no = (no or "").strip().upper()
    if "-" in no:
        return no
    m = re.match(r"^(.*?)(\d{4})$", no)
    return f"{m.group(1)}-{m.group(2)}" if m and m.group(1) else no


def parse_rows(rows) -> list[dict]:
    out = []
    for r in rows or []:
        try:
            d = dt.datetime.strptime(r["date"], "%Y-%m-%d %H:%M")
        except (KeyError, ValueError, TypeError):
            continue
        out.append({"date": d, "emu": emu_label(r.get("emu_no", "")),
                    "train": str(r.get("train_no", "")).strip().upper()})
    out.sort(key=lambda x: x["date"])
    return out


# ----------------------------------------------------------------- 取得した情報の保存と、取得間隔の設定
DEFAULT_SETTINGS = {
    # 取得から何時間たったら、URLから取り直してよいか(0 = いつも取り直す)
    "max_age_hours": {"train": 1.0, "train_today": 0.25, "emu": 1.0, "board": 24.0, "route": 168.0,
                      "poi": 720.0, "feature": 720.0, "search": 720.0, "other": 24.0},
    "excel_days": 31,            # Excelの「車両運用」に出す日数(最新の日から数える。0 = 記録のあるすべての日)
    "interval": 0.3,             # 通信と通信の間を、最低これだけ(秒)あける
    "offline": False,            # True: 保存データだけを使う(通信しない)
    "always_network": False,     # True: 保存データがあっても、いつも通信する
}
CATEGORY_LABELS = {
    "train": "列車の充当履歴(api.rail.re/train)", "train_today": "本日の充当の推定に使う列車の充当履歴",
    "emu": "車両の履歴(api.rail.re/emu)", "board": "発着表・発車表(駅ごと)", "route": "列車の停車駅(route)",
    "poi": "駅の路線情報(poi)", "feature": "路線の駅一覧(feature)", "search": "駅名の検索", "other": "その他",
}


def url_category(url: str) -> str:
    for key, cat in (("api.rail.re/train/", "train"), ("api.rail.re/emu/", "emu"), ("/api/stationroute/", "board"),
                     ("/api/cn7extdeparture/", "board"), ("/api/route/", "route"), ("/api/poi/", "poi"),
                     ("/api/feature/", "feature"), ("/api/search", "search")):
        if key in url:
            return cat
    return "other"


class Settings:
    def __init__(self, path: str | None = None):
        self.path = path
        self.d = copy.deepcopy(DEFAULT_SETTINGS)
        if path and os.path.exists(path):
            try:
                with open(path, encoding="utf-8") as f:
                    loaded = json.load(f)
                for k, v in loaded.items():
                    if k == "max_age_hours" and isinstance(v, dict):
                        self.d[k].update({kk: float(vv) for kk, vv in v.items()})
                    elif k in self.d:
                        self.d[k] = v
            except (OSError, ValueError):
                pass

    def hours(self, cat: str) -> float:
        m = self.d["max_age_hours"]
        return float(m.get(cat, m["other"]))

    def save(self):
        if self.path:
            with open(self.path, "w", encoding="utf-8") as f:
                json.dump(self.d, f, ensure_ascii=False, indent=1)


class Cache:
    """取得した応答(URLごと)と、車両・列車の記録を、SQLite に残す。
    記録(emu_rec・train_rec)は取り直しても消さずに足していくので、古い履歴が上書きで失われない。"""

    def __init__(self, path: str = ":memory:"):
        self.path = path
        self.lock = threading.RLock()
        self.db = sqlite3.connect(path, check_same_thread=False)
        with self.lock:
            self.db.executescript("""
              CREATE TABLE IF NOT EXISTS http(url TEXT PRIMARY KEY, fetched REAL NOT NULL, status INTEGER NOT NULL, body TEXT);
              CREATE TABLE IF NOT EXISTS emu_rec(emu TEXT, date TEXT, train TEXT, PRIMARY KEY(emu, date, train));
              CREATE TABLE IF NOT EXISTS train_rec(train TEXT, date TEXT, emu TEXT, PRIMARY KEY(train, date, emu));
              CREATE TABLE IF NOT EXISTS cov(emu TEXT, start TEXT, end TEXT, PRIMARY KEY(emu, start));
            """)
            self.db.commit()

    def get(self, url: str):
        with self.lock:
            r = self.db.execute("SELECT fetched, status, body FROM http WHERE url=?", (url,)).fetchone()
        return (r[0], r[1], json.loads(r[2]) if r[2] is not None else None) if r else None

    def put(self, url: str, data, status: int = 200):
        with self.lock:
            self.db.execute("INSERT OR REPLACE INTO http(url, fetched, status, body) VALUES (?,?,?,?)",
                            (url, time.time(), status, json.dumps(data, ensure_ascii=False) if data is not None else None))
            self.db.commit()

    @staticmethod
    def _ts(d: dt.datetime) -> str:
        return d.strftime("%Y-%m-%d %H:%M")

    def add_emu(self, emu: str, rows: list[dict]):
        with self.lock:
            self.db.executemany("INSERT OR IGNORE INTO emu_rec(emu, date, train) VALUES (?,?,?)",
                                [(emu, self._ts(r["date"]), r["train"]) for r in rows])
            self.db.commit()

    def emu_rows(self, emu: str) -> list[dict]:
        with self.lock:
            rs = self.db.execute("SELECT date, train FROM emu_rec WHERE emu=? ORDER BY date, train", (emu,)).fetchall()
        return [{"date": dt.datetime.strptime(d, "%Y-%m-%d %H:%M"), "emu": emu, "train": t} for d, t in rs]

    def add_train(self, train: str, rows: list[dict]):
        with self.lock:
            self.db.executemany("INSERT OR IGNORE INTO train_rec(train, date, emu) VALUES (?,?,?)",
                                [(train, self._ts(r["date"]), r["emu"]) for r in rows])
            self.db.commit()

    def train_rows(self, train: str) -> list[dict]:
        with self.lock:
            rs = self.db.execute("SELECT date, emu FROM train_rec WHERE train=? ORDER BY date, emu", (train,)).fetchall()
        return [{"date": dt.datetime.strptime(d, "%Y-%m-%d %H:%M"), "emu": e, "train": train} for d, e in rs]

    def add_cov(self, emu: str, start: dt.date, end: dt.date):
        """「この期間は記録が全部そろっている」という範囲を足す(重なる範囲はまとめる)。"""
        with self.lock:
            iv = [(dt.date.fromisoformat(a), dt.date.fromisoformat(b)) for a, b in
                  self.db.execute("SELECT start, end FROM cov WHERE emu=?", (emu,)).fetchall()] + [(start, end)]
            self.db.execute("DELETE FROM cov WHERE emu=?", (emu,))
            self.db.executemany("INSERT INTO cov(emu, start, end) VALUES (?,?,?)",
                                [(emu, a.isoformat(), b.isoformat()) for a, b in merge_date_intervals(iv)])
            self.db.commit()

    def coverage(self, emu: str) -> list[tuple]:
        with self.lock:
            rs = self.db.execute("SELECT start, end FROM cov WHERE emu=? ORDER BY start", (emu,)).fetchall()
        return [(dt.date.fromisoformat(a), dt.date.fromisoformat(b)) for a, b in rs]

    def emus(self) -> list[str]:
        with self.lock:
            return [r[0] for r in self.db.execute("SELECT DISTINCT emu FROM emu_rec ORDER BY emu").fetchall()]

    def stats(self) -> dict:
        with self.lock:
            q = lambda sql: self.db.execute(sql).fetchone()[0]
            out = {"urls": q("SELECT COUNT(*) FROM http"), "not_found": q("SELECT COUNT(*) FROM http WHERE status=404"),
                   "emu_records": q("SELECT COUNT(*) FROM emu_rec"), "train_records": q("SELECT COUNT(*) FROM train_rec"),
                   "emus": q("SELECT COUNT(DISTINCT emu) FROM emu_rec")}
        out["size_mb"] = round(os.path.getsize(self.path) / 1048576, 2) if self.path != ":memory:" and os.path.exists(self.path) else 0
        return out


def merge_date_intervals(iv: list[tuple]) -> list[tuple]:
    """日付の範囲(開始, 終了)を、重なる・隣り合うものどうしまとめる。"""
    out = []
    for a, b in sorted(iv):
        if out and a <= out[-1][1] + dt.timedelta(days=1):
            out[-1] = (out[-1][0], max(out[-1][1], b))
        else:
            out.append((a, b))
    return out


class Net:
    """通信の窓口の設定。保存先(cache)と取得間隔(settings)を持つ。cache が None なら、保存せずに毎回通信する。"""

    def __init__(self):
        self.cache: Cache | None = None
        self.settings = Settings()
        self.stats = Counter()
        self.local = threading.local()
        self._t_last = 0.0
        self._lock = threading.Lock()

    def configure(self, cache_path: str | None = None, settings_path: str | None = None):
        self.cache = Cache(cache_path) if cache_path else None
        self.settings = Settings(settings_path)

    def throttle(self):
        with self._lock:
            interval = float(self.settings.d["interval"])
            wait = interval - (time.time() - self._t_last)
            if 0 < wait <= interval:         # 時計が巻き戻って、待ち時間が間隔を超えるときは待たない
                time.sleep(wait)
            self._t_last = time.time()

    def info(self):
        return getattr(self.local, "info", None)

    def text(self) -> str:
        return f"通信{self.stats['net']}回・保存データ{self.stats['cache']}回" + (f"・古い保存データ{self.stats['stale']}回" if self.stats["stale"] else "")


NET = Net()


def fetch_cached(url: str, force: bool = False, max_age: float | None = None):
    """URLの応答を返す。保存データが新しければ通信せずにそれを使い、古ければ通信して保存し直す。
    max_age(時間)を渡すと、設定の代わりにそれを使う。404 も保存し、同じURLを何度も取りに行かない。"""
    net = NET
    if net.cache is None:
        net.stats["net"] += 1
        net.local.info = {"source": "net", "fetched": time.time()}
        return http_json(url)
    st = net.settings.d
    hit = net.cache.get(url)
    if hit:
        age_h = net.settings.hours(url_category(url)) if max_age is None else max_age
        fresh = (time.time() - hit[0]) < age_h * 3600
        if st["offline"] or (fresh and not force and not st["always_network"]):
            net.stats["cache"] += 1
            net.local.info = {"source": "cache", "fetched": hit[0]}
            if hit[1] == 404:
                raise NotFound(url)
            return hit[2]
    if st["offline"]:
        raise ApiError("保存データだけを使う設定です(このURLの保存データがありません)")
    net.throttle()
    try:
        raw = http_json(url)
    except NotFound:
        net.cache.put(url, None, 404)
        net.stats["net"] += 1
        net.local.info = {"source": "net", "fetched": time.time()}
        raise
    except ApiError:
        if hit and hit[1] == 200:                     # 通信できないときは、古くても保存データを使う
            net.stats["stale"] += 1
            net.local.info = {"source": "stale", "fetched": hit[0]}
            return hit[2]
        raise
    data = maybe_decode(raw)
    net.cache.put(url, data, 200)
    net.stats["net"] += 1
    net.local.info = {"source": "net", "fetched": time.time()}
    return data


class Api:
    """api.rail.re の窓口。fetch を差し替えればテストできる(省略すると、保存データと取得間隔の設定を使う)。
    records に Cache を渡すと、車両・列車の記録を取り直すたびにためていき、古い分を残したまま返す。"""

    def __init__(self, fetch=None, delay: float = 0.3, ttl: int = 600, records: "Cache | None" = None):
        self.fetch, self.delay, self.ttl, self.cache = fetch, delay, ttl, {}
        self.records = records
        self._force, self._forced = set(), set()

    def invalidate(self, prefix: str):
        """prefix(例: "train/")で始まる取得を、次に1回だけ、保存データを使わず通信する。"""
        self.cache = {k: v for k, v in self.cache.items() if not k.startswith(prefix)}
        self._force.add(prefix)
        self._forced = {x for x in self._forced if not x.startswith(prefix)}

    def _get(self, path: str, max_age: float | None = None):
        now = time.time()
        hit = self.cache.get(path)
        if hit and now - hit[0] < self.ttl:
            return hit[1]
        url = f"{API_BASE}/{path}"
        force = any(path.startswith(p) for p in self._force) and path not in self._forced
        if self.fetch is None:
            data = fetch_cached(url, force=force, max_age=max_age)
        else:
            data = self.fetch(url)
            if self.delay:
                time.sleep(self.delay)
        if force:
            self._forced.add(path)
        self.cache[path] = (now, data)
        return data

    def _fetched_at(self) -> float:
        info = NET.info() if self.fetch is None else None
        return info["fetched"] if info else time.time()

    def train(self, no: str, max_age: float | None = None) -> list[dict]:
        no = no.strip().upper()
        try:
            rows = parse_rows(self._get(f"train/{no}", max_age))
        except NotFound:
            raise NotFound(f"列車 {no} の記録が api.rail.re に見つかりません")
        if self.records:
            self.records.add_train(no, rows)
            rows = self.records.train_rows(no)
        return rows

    def emu(self, no: str) -> list[dict]:
        label = emu_label(no)
        try:
            rows = parse_rows(self._get(f"emu/{label}"))
        except NotFound:
            try:
                if label != no:
                    rows = parse_rows(self._get(f"emu/{no}"))
                else:
                    raise NotFound(label)
            except NotFound:
                raise NotFound(f"車両 {label} の履歴が api.rail.re に見つかりません")
        if self.records:
            self.records.add_emu(label, rows)
            self._cover(label, rows, self._fetched_at())
            rows = self.records.emu_rows(label)
        return rows

    def _cover(self, label: str, rows: list[dict], ts: float):
        """この取得で「記録が全部そろっている」範囲を覚える。30件で打ち切られた応答は、最初の日が途中かもしれない。"""
        if not rows:
            return
        end = service_day(dt.datetime.utcfromtimestamp(ts) + dt.timedelta(hours=8)) - dt.timedelta(days=1)
        first = service_day(min(r["date"] for r in rows))
        start = first + dt.timedelta(days=1) if len(rows) >= 30 else first
        if start <= end:
            self.records.add_cov(label, start, end)

    def coverage(self, emu: str):
        return self.records.coverage(emu_label(emu)) if self.records else None


class Board:
    """駅1つの発着表。stationroute(from/to/arr/dep あり)と cn7extdeparture(to/dep のみ)の両方を読める。"""

    def __init__(self, data=None):
        self.station, self.update, self.kind = "", "", "departure"
        self.map: dict[str, dict] = {}      # 列車番号 -> 最初の1行
        self.items: list[dict] = []         # 全ての行
        if data:
            self.load(data)

    def load(self, data: dict):
        names = [h.get("name", "") for h in data.get("hash", [])]
        name = lambda i: names[i] if isinstance(i, int) and 0 <= i < len(names) else ""
        self.station = data.get("station") or (names[0] if names else "")
        self.update = data.get("update", "")
        rows = data.get("list", [])
        self.kind = "route" if any("from" in it for it in rows) else "departure"
        self.map, self.items = {}, []
        for it in rows:
            train = str(it.get("opid", "")).upper()
            fr = name(it["from"]) if "from" in it else self.station
            to = name(it.get("to"))
            dep, arr = it.get("dep", ""), it.get("arr", "")
            if self.kind == "route":
                if fr == self.station and to == self.station:
                    role = "当駅発着"
                elif fr == self.station:
                    role = "当駅始発"
                elif to == self.station:
                    role = "当駅終着"
                else:
                    role = "途中停車"        # 自駅が始発でも終着でもない = 停車(arr/dep が別の時刻)
            else:
                role = "発車"                # 発車表(cn7extdeparture)は出る列車だけ。始発かどうかは不明
            self.items.append({"train": train, "service": it.get("service", ""), "route": it.get("route", ""),
                               "from": fr, "to": to,
                               "dep": dep, "arr": arr, "role": role,
                               "time": arr if role == "当駅終着" else dep})
            self.map.setdefault(train, {"kind": self.kind, "from": fr, "to": to, "dep": dep, "arr": arr,
                                        "route": it.get("route", "")})

    @classmethod
    def from_file(cls, path: str):
        b = cls()
        if os.path.exists(path):
            with open(path, encoding="utf-8") as f:
                b.load(json.load(f))
        return b

    def info(self, train: str):
        return self.map.get(train)


class BoardSet:
    """複数駅の発車表。駅IDは、取得した発車表の hash(行先の駅一覧)から増えていく。"""

    def __init__(self, path: str | None = None):
        self.path = path
        self.known: dict[str, str] = {DEFAULT_KID: "深圳"}   # 駅ID -> 駅名
        self.boards: dict[str, dict] = {}                     # 駅ID -> {station, update, enabled, data}
        self._maps: dict[str, Board] = {}
        if path and os.path.exists(path):
            with open(path, encoding="utf-8") as f:
                d = json.load(f)
            self.known.update(d.get("known", {}))
            self.boards = d.get("boards", {})
        self._rebuild()

    @classmethod
    def load(cls, path: str, legacy: str | None = None):
        bs = cls(path)
        if not bs.boards and legacy and os.path.exists(legacy):      # 旧版の departure_board.json を引き継ぐ
            with open(legacy, encoding="utf-8") as f:
                bs.add_response(DEFAULT_KID, json.load(f))
        return bs

    def _rebuild(self):
        self._maps = {kid: Board(b["data"]) for kid, b in self.boards.items()}

    def save(self):
        if not self.path:
            return
        tmp = self.path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump({"known": self.known, "boards": self.boards}, f, ensure_ascii=False)
        os.replace(tmp, self.path)

    def add_response(self, kid: str, data) -> str:
        if not isinstance(data, dict) or "list" not in data:
            raise ApiError("発車表の形式ではありません")
        for h in data.get("hash", []):
            if h.get("kid") and h.get("name"):
                self.known[h["kid"]] = h["name"]
        station = data.get("station") or self.known.get(kid) or kid[:8]
        self.known[kid] = station
        old = self.boards.get(kid, {})
        self.boards[kid] = {"station": station, "update": data.get("update", ""),
                            "enabled": old.get("enabled", True), "data": data}
        self._rebuild()
        self.save()
        return station

    def fetch(self, kid: str, fetch=None, force: bool = False) -> str:
        """発着表(stationroute)を取る。なければ発車表(cn7extdeparture)にする。保存データが新しければ通信しない。"""
        f = fetch or (lambda u: fetch_cached(u, force=force))
        try:
            data = maybe_decode(f(STATIONROUTE_URL_TEMPLATE.format(kid=kid)))
        except ApiError:
            data = maybe_decode(f(DEPARTURE_URL_TEMPLATE.format(kid=kid)))
        return self.add_response(kid, data)

    def route_key(self, train: str) -> str:
        """発着表に載っている route の値(例: CN/C9108)。なければ CN/<列車番号>。"""
        for kid, b in self.boards.items():
            e = self._maps[kid].info(train.strip().upper())
            if e and e.get("route"):
                return e["route"]
        return f"CN/{train.strip().upper()}"

    def remove(self, kid: str):
        self.boards.pop(kid, None)
        self._rebuild()
        self.save()

    def set_enabled(self, kid: str, on: bool):
        if kid in self.boards:
            self.boards[kid]["enabled"] = on
            self.save()

    @staticmethod
    def parse_kid(text: str):
        m = re.search(r"[0-9a-fA-F]{32}", text or "")
        return m.group(0).lower() if m else None

    def stations(self) -> list[dict]:
        rows = []
        for kid in set(self.known) | set(self.boards):
            b = self.boards.get(kid)
            rows.append({"kid": kid, "name": (b or {}).get("station") or self.known.get(kid, kid[:8]),
                         "loaded": bool(b), "count": len(self._maps[kid].map) if b else 0,
                         "update": (b or {}).get("update", ""), "enabled": (b or {}).get("enabled", True)})
        rows.sort(key=lambda r: (not r["loaded"], r["name"]))
        return rows

    def view(self, kid: str) -> list[dict]:
        """駅の発着表(時刻順)。"""
        if kid not in self._maps:
            return []
        return sorted(self._maps[kid].items, key=lambda r: (r["time"], r["train"]))

    def stops(self, train: str) -> list[dict]:
        """列車の停車駅と発着時刻。取得済み(使用ON)の発着表から集める。
        始発駅・終着駅は、表を取っていなくても名前だけ出す。"""
        train = train.strip().upper()
        st, origin, dest = {}, "", ""
        for kid, b in self.boards.items():
            if not b.get("enabled", True):
                continue
            e = self._maps[kid].info(train)
            if not e:
                continue
            s_ = st.setdefault(b["station"], {"arr": "", "dep": ""})
            s_["arr"], s_["dep"] = s_["arr"] or e["arr"], s_["dep"] or e["dep"]
            if e["kind"] == "route":
                origin, dest = origin or e["from"], dest or e["to"]
            else:
                dest = dest or e["to"]
        if not st:
            return []
        for n in (origin, dest):
            if n:
                st.setdefault(n, {"arr": "", "dep": ""})
        mins = {n: hm_to_min(v["dep"] or v["arr"]) for n, v in st.items() if (v["dep"] or v["arr"])}
        if mins and max(mins.values()) - min(mins.values()) > 720:       # 日付をまたぐ列車
            mins = {n: m + 1440 if m < 720 else m for n, m in mins.items()}
        order = sorted(st, key=lambda n: (n != origin, n == dest, mins.get(n, 99999)))
        out = []
        for n in order:
            v = dict(st[n])
            role = "始発" if n == origin else "終着" if n == dest else ""
            if role == "始発":
                v["arr"] = ""
            if role == "終着":
                v["dep"] = ""
            out.append({"station": n, "arr": v["arr"], "dep": v["dep"], "role": role})
        return out

    def lookup(self, train: str, prev_to: str | None = None):
        """列車番号 -> {from, dep, to, arr}(分かる項目だけ)。
        発着表(stationroute)があれば始発駅・終着駅をそこから取る。発車表だけのときは、
        前の列車の着駅と同じ駅、なければ最も早い発時刻の駅を発駅とする。"""
        ents = []
        for kid, b in self.boards.items():
            if b.get("enabled", True):
                e = self._maps[kid].info(train)
                if e:
                    ents.append((b["station"], e))
        if not ents:
            return None
        routes = [x for x in ents if x[1]["kind"] == "route"]
        if routes:
            fr, to = routes[0][1]["from"], routes[0][1]["to"]
        else:
            pick = next((x for x in ents if x[0] == prev_to), None) or min(ents, key=lambda x: x[1]["dep"])
            fr, to = pick[0], pick[1]["to"]
        dep = next((e["dep"] for st, e in ents if st == fr and e["dep"]), "")
        arr = next((e["arr"] for st, e in ents if st == to and e["arr"]), "")
        return {"from": fr, "dep": dep, "to": to, "arr": arr}


# ----------------------------------------------------------------- 運用の組み立て
def chains_from_history(hist: list[dict], today: dt.date, coverage: list | None = None) -> dict:
    """車両の履歴(昇順) -> {運用日: その日の列車の並び}。
    coverage(記録が全部そろっている日付の範囲)を渡すと、その外の日は「途中かもしれない」とする。"""
    by = defaultdict(list)
    for r in hist:
        by[service_day(r["date"])].append(r)
    if not by:
        return {}
    first = min(by)
    full = len(hist) >= 30          # 30件で打ち切られている → 最初の日は途中からかもしれない
    complete = (lambda d: any(a <= d <= b for a, b in coverage)) if coverage else None
    out = {}
    for day, rs in by.items():
        rs.sort(key=lambda r: r["date"])
        seen, trains, mins = set(), [], []
        for r in rs:
            if r["train"] in seen:
                continue
            seen.add(r["train"])
            trains.append(r["train"])
            mins.append(minutes_of_day(r["date"]))
        out[day] = {"emu": rs[0]["emu"], "day": day.isoformat(), "trains": trains, "mins": mins,
                    "edge": (not complete(day)) if complete else bool(full and day == first),
                    "progress": day == today}
    return out


def _mode_time(values: list[int]) -> int:
    c = Counter(values)
    top = max(c.values())
    cands = sorted(v for v, k in c.items() if k == top)
    return cands[len(cands) // 2]


def build_consensus(chains: list[dict]) -> list[dict]:
    """複数日の並びから、運用の列車一覧(時刻順)を作る。欠落(?)は、駅が分かってから fill_stations で入れる。"""
    m = len(chains)
    times, count = defaultdict(list), Counter()
    for c in chains:
        for t, mins in zip(c["trains"], c["mins"]):
            times[t].append(mins)
            count[t] += 1
    legs = [{"train": t, "rec_min": _mode_time(ms), "n": count[t], "kind": "ok"} for t, ms in times.items()]
    legs.sort(key=lambda x: (x["rec_min"], x["train"]))
    for lg in legs:
        if lg["n"] == 1 and m >= EST_MIN_DAYS:
            lg["kind"] = "est"
    for lg in legs:
        lg["rec"] = hhmm(lg["rec_min"])
    return legs


def fill_stations(legs: list[dict], boards: "BoardSet | None") -> list[dict]:
    """発駅・発時刻・着駅を埋めて、新しい一覧を返す。
    発車表・発着表にない列車は、前後の列車からつなげて補う(その駅は、欠落の判定には使わない)。
    欠落(?)は、「前の列車の着駅」と「次の列車の発駅」が、どちらも発着表で分かっていて、違うところに入れる。
    その間に、記録にない列車が走っているはずだからです。"""
    legs = [l for l in legs if l["kind"] != "gap"]            # 古い保存データの欠落は捨てて、駅で判定し直す
    prev = None
    for lg in legs:
        lg["from"] = lg["dep"] = lg["to"] = lg["arr"] = ""
        lg["from_src"] = lg["to_src"] = ""
        info = boards.lookup(lg["train"], prev["to"] if prev else None) if boards else None
        if info:
            lg.update(info)
            lg["from_src"] = lg["to_src"] = "board"
        elif prev and prev.get("to"):
            lg["from"], lg["from_src"] = prev["to"], "infer"
        prev = lg
    for i in range(len(legs) - 1):               # 着駅が不明なら、次の列車の発駅を着駅とする
        a, b = legs[i], legs[i + 1]
        if not a["to"] and b["from"]:
            a["to"], a["to_src"] = b["from"], "infer"
    out = []
    for i, lg in enumerate(legs):
        out.append(lg)
        if i + 1 < len(legs):
            nxt = legs[i + 1]
            if lg["to_src"] == "board" and nxt["from_src"] == "board" and lg["to"] != nxt["from"]:
                out.append({"train": None, "kind": "gap", "rec": "", "rec_min": None, "n": 0, "from": lg["to"], "to": nxt["from"],
                            "dep": "", "arr": "", "from_src": "", "to_src": ""})
    return out


def make_note(days: list[dict], m: int) -> str:
    items = [f"{d['emu'].split('-')[-1]}({int(d['day'][5:7])}/{int(d['day'][8:])}{'*' if d['partial'] else ''})"
             for d in days]
    return f"確認{m}日: " + "、".join(items[:6]) + ("…" if len(items) > 6 else "")


def build_diagram(api: Api, train_no: str, max_days: int = 10, boards: "BoardSet | None" = None, progress=None) -> dict:
    say = progress or (lambda s: None)
    train_no = train_no.strip().upper()
    say(f"{train_no}  充当履歴を取得中…")
    hist = api.train(train_no)
    if not hist:
        raise NotFound(f"{train_no} の記録が見つかりません")
    tag = f"{train_no} ({hist[-1]['emu']})"          # 例: G9630 (CR400BFS-5377) = 列車(いちばん新しい充当車両)
    picked = {}
    for r in sorted(hist, key=lambda r: r["date"], reverse=True):
        picked.setdefault(service_day(r["date"]), r)
        if len(picked) >= max_days:
            break
    today = china_today()
    emus = []
    for r in picked.values():
        if r["emu"] not in emus:
            emus.append(r["emu"])
    all_chains, windows = {}, {}
    for i, emu in enumerate(emus, 1):
        say(f"{tag}  車両 {emu} の履歴を取得中 ({i}/{len(emus)})")
        try:
            hist_e = api.emu(emu)
        except NotFound:
            hist_e = []
        cov = api.coverage(emu) if hasattr(api, "coverage") else None
        ch = chains_from_history(hist_e, today, cov or None)
        for c in ch.values():
            all_chains[f"{emu}|{c['day']}"] = c
        if ch:
            windows[emu] = ([{"first": a.isoformat(), "end": b.isoformat()} for a, b in cov] if cov else
                            [{"first": min(ch).isoformat(), "end": max(max(ch), today - dt.timedelta(days=1)).isoformat()}])
    target, skipped, sdetail = [], [], []
    for day, r in sorted(picked.items()):
        c = all_chains.get(f"{r['emu']}|{day.isoformat()}")
        if c and train_no in c["trains"]:
            target.append(c)
            continue
        skipped.append(day.isoformat())
        w = windows.get(r["emu"])
        iso = day.isoformat()
        if not w:
            why = "車両の記録なし"
        elif iso < min(x["first"] for x in w):
            why = f"履歴の範囲外(履歴は{min(x['first'] for x in w)[5:]}以降)"
        elif not any(x["first"] <= iso <= x["end"] for x in w):
            why = "本日の記録はまだありません" if day >= today else "取得範囲の外(その日の記録は未取得)"
        elif c:
            why = "その日の記録に該当列車なし"
        else:
            why = "その日の記録なし"
        sdetail.append({"day": day.isoformat(), "emu": r["emu"], "reason": why})
    if not target:
        raise NoVehicleRecord("車両側の履歴に該当日の記録がありません",
                              [f"{d['day']} {d['emu']}: {d['reason']}" for d in sdetail])
    legs = build_consensus(target)
    legs = fill_stations(legs, boards)
    real = [l for l in legs if l["kind"] != "gap"]
    names = {l["train"] for l in real}
    days = []
    for c in target:
        frac = len(set(c["trains"]) & names) / len(names)
        days.append({"day": c["day"], "emu": c["emu"], "trains": c["trains"],
                     "match": round(frac, 2), "edge": c["edge"], "progress": c["progress"],
                     "partial": frac < 0.8 or c["edge"] or c["progress"]})
    first = real[0]["train"]
    return {"query": train_no, "id": first, "name": f"{first}運用", "legs": legs, "m": len(target),
            "days": days, "skipped": skipped, "skipped_detail": sdetail, "note": make_note(days, len(target)),
            "all_chains": all_chains, "windows": windows,
            "made": dt.datetime.now().strftime("%Y-%m-%d %H:%M")}


# ----------------------------------------------------------------- 保存
def merge_chain(old: dict | None, new: dict) -> dict:
    """同じ車両・同じ日の並びを合わせる。すでに保存してある列車(とその時刻)は残し、足りない列車だけ足す。"""
    if not old:
        return new
    d = dict(zip(old["trains"], old["mins"]))
    for t, m in zip(new["trains"], new["mins"]):
        d.setdefault(t, m)
    pairs = sorted(d.items(), key=lambda p: (p[1], p[0]))
    return {"emu": old["emu"], "day": old["day"], "trains": [t for t, _ in pairs], "mins": [m for _, m in pairs],
            "edge": bool(old.get("edge") and new.get("edge")), "progress": bool(new.get("progress"))}


class Store:
    def __init__(self, path: str | None = None):
        self.path = path
        self.lock = threading.RLock()      # 一括照合のスレッドと画面から同時に触るため
        self.d = {"diagrams": {}, "chains": {}, "windows": {}, "checks": {}, "routes": {}, "poi": {}, "rails": {},
                  "notes": {}, "links": {}}
        if path and os.path.exists(path):
            with open(path, encoding="utf-8") as f:
                self.d.update(json.load(f))
        self.d.setdefault("checks", {})
        self.d.setdefault("routes", {})
        self.d.setdefault("poi", {})
        self.d.setdefault("rails", {})
        self.d.setdefault("notes", {})
        self.d.setdefault("links", {})
        for emu, w in list(self.d["windows"].items()):          # 旧版: 1つの範囲 → 範囲のリスト
            if isinstance(w, dict):
                self.d["windows"][emu] = [w]

    def flush(self):
        if not self.path:
            return
        with self.lock:
            tmp = self.path + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(self.d, f, ensure_ascii=False, indent=1)
            os.replace(tmp, self.path)

    @staticmethod
    def _trains(legs) -> set:
        return {l["train"] for l in legs if l["kind"] != "gap"}

    def find_similar(self, res: dict):
        a = self._trains(res["legs"])
        best, bs = None, 0.0
        with self.lock:
            for did, d in self.d["diagrams"].items():
                b = self._trains(d["legs"])
                inter = len(a & b)
                score = inter / min(len(a), len(b)) if a and b else 0
                if inter >= 2 and score >= 0.5 and score > bs:
                    best, bs = did, score
        return best

    def find_by_train(self, no: str):
        no = no.strip().upper()
        with self.lock:
            for d in self.d["diagrams"].values():
                if no in self._trains(d["legs"]):
                    return d
        return None

    def save(self, res: dict, replace_id: str | None = None, flush: bool = True) -> str:
        with self.lock:
            did = replace_id or res["id"]
            if not replace_id:
                base, k = did, 2
                while did in self.d["diagrams"]:
                    did, k = f"{base}-{k}", k + 1
            self.d["diagrams"][did] = {"id": did, "name": f"{did}運用", "legs": res["legs"], "m": res["m"],
                                       "note": res["note"], "updated": res["made"]}
            self._merge(res["all_chains"], res["windows"])
            for lg in res["legs"]:                      # この運用の列車は「照合済み」にする
                if lg["kind"] != "gap":
                    self.d["checks"][lg["train"]] = {"status": "ok", "at": res["made"], "diagram": did,
                                                     "m": res["m"], "skipped": len(res.get("skipped", []))}
            if flush:
                self.flush()
            return did

    def delete(self, did: str):
        with self.lock:
            self.d["diagrams"].pop(did, None)
            self.d["checks"] = {t: c for t, c in self.d["checks"].items()
                                if not (c.get("status") == "ok" and c.get("diagram") == did)}
            self.flush()

    def _merge(self, chains: dict, windows: dict):
        """日別の並びと取得範囲を、保存済みのものに足す。古い日の記録や、すでにある列車は消さない・上書きしない。"""
        for key, new in chains.items():
            self.d["chains"][key] = merge_chain(self.d["chains"].get(key), new)
        for emu, wl in windows.items():
            wl = [wl] if isinstance(wl, dict) else wl
            old = [(dt.date.fromisoformat(w["first"]), dt.date.fromisoformat(w["end"])) for w in self.d["windows"].get(emu, [])]
            new = [(dt.date.fromisoformat(w["first"]), dt.date.fromisoformat(w["end"])) for w in wl]
            self.d["windows"][emu] = [{"first": a.isoformat(), "end": b.isoformat()} for a, b in merge_date_intervals(old + new)]

    def add_chains(self, chains: dict, windows: dict):
        with self.lock:
            self._merge(chains, windows)
            self.flush()

    # ---- ノートと、日をまたぐ連携(入庫駅・翌日の運用)。kind は "diagram"(運用)・"train"(列車)・"vehicle"(車両)
    def get_note(self, kind: str, ident: str):
        with self.lock:
            return self.d["notes"].get(f"{kind}:{ident}")

    def set_note(self, kind: str, ident: str, text: str, flush: bool = True):
        with self.lock:
            key = f"{kind}:{ident}"
            if text.strip():
                self.d["notes"][key] = {"text": text.strip("\n"), "updated": dt.datetime.now().strftime("%Y-%m-%d %H:%M")}
            else:
                self.d["notes"].pop(key, None)
            if flush:
                self.flush()

    def get_link(self, did: str):
        with self.lock:
            return self.d["links"].get(did)

    def set_link(self, did: str, stable: str = "", nxt: str = "", flush: bool = True):
        """stable = 入庫駅(自動の駅を上書きする)、nxt = 翌日の運用(手動で決めたもの)。どちらも空なら消す。"""
        with self.lock:
            if stable.strip() or nxt.strip():
                self.d["links"][did] = {"stable": stable.strip(), "next": nxt.strip(),
                                        "updated": dt.datetime.now().strftime("%Y-%m-%d %H:%M")}
            else:
                self.d["links"].pop(did, None)
            if flush:
                self.flush()

    def import_records(self, cache: "Cache"):
        """保存データ(http_cache.sqlite)にためた車両の記録を、日別の並びとして取り込む(Excelで古い履歴まで見るため)。"""
        today = china_today()
        with self.lock:
            for emu in cache.emus():
                cov = cache.coverage(emu) or None
                ch = chains_from_history(cache.emu_rows(emu), today, cov)
                wins = [{"first": a.isoformat(), "end": b.isoformat()} for a, b in cov] if cov else []
                self._merge({f"{emu}|{c['day']}": c for c in ch.values()}, {emu: wins} if wins else {})

    def get_cache(self, kind: str, key: str):
        with self.lock:
            return self.d[kind].get(key)

    def put_cache(self, kind: str, key: str, val: dict, flush: bool = True):
        with self.lock:
            self.d[kind][key] = val
            if flush:
                self.flush()

    def get_route(self, train: str):
        with self.lock:
            return self.d["routes"].get(train.strip().upper())

    def put_route(self, train: str, route: dict, flush: bool = True):
        with self.lock:
            self.d["routes"][train.strip().upper()] = route
            if flush:
                self.flush()

    def record_failure(self, train: str, exc: Exception, flush: bool = True) -> bool:
        """検索で「車両側に記録なし」「列車の記録なし」だった列車を覚えておく(何度も取得しないように)。"""
        now = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        with self.lock:
            if isinstance(exc, NoVehicleRecord):
                self.d["checks"][train] = {"status": "novehicle", "at": now, "detail": list(exc.detail)[:10]}
            elif isinstance(exc, NotFound):
                self.d["checks"][train] = {"status": "notrain", "at": now, "detail": [str(exc)]}
            else:
                return False
            if flush:
                self.flush()
            return True

    def check_info(self, train: str):
        with self.lock:
            ci = self.d["checks"].get(train)
            if ci:
                return ci
            d = self.find_by_train(train)           # 運用に含まれていれば、照合済みとみなす
            return {"status": "ok", "diagram": d["id"], "m": d.get("m", "?"), "skipped": 0, "at": d.get("updated", "")} if d else None

    def is_checked(self, train: str) -> bool:
        return self.check_info(train) is not None

    def resolve(self, chain: dict):
        """その日の並びが、保存済みのどの運用にあたるか。なければ「始発の列車番号?」"""
        trains = set(chain["trains"])
        best, bi, bs = None, 0, 0.0
        with self.lock:
            for did, d in self.d["diagrams"].items():
                dts = self._trains(d["legs"])
                inter = len(trains & dts)
                score = inter / len(trains)
                if inter and (score > bs or (score == bs and inter > bi)):
                    best, bi, bs = did, inter, score
            if best and bs >= 0.5:
                n = len(self._trains(self.d["diagrams"][best]["legs"]))
                return best, (bi / n < 0.8 or chain["edge"] or chain["progress"])
        return chain["trains"][0] + "?", False


def check_text(ci) -> str:
    """発車表の「照合」列に出す文字。"""
    if not ci:
        return "未照合"
    st = ci.get("status")
    if st == "ok":
        k = ci.get("skipped", 0)
        return f"照合済 {ci.get('m', '?')}日" + (f"(欠{k})" if k else "")
    return {"novehicle": "車両記録なし", "notrain": "列車記録なし"}.get(st, "未照合")


def batch_check(api: Api, trains: list[str], store: Store, boards: "BoardSet | None" = None, max_days: int = 10,
                skip_done: bool = True, progress=None, cancel=None, max_workers: int = 4) -> dict:
    """列車をスレッドプールで並行照合し、結果の保存は1か所で順番に行う。

    API取得・運用組み立ては並行化する一方、Storeへの書き込みはこの関数の
    メイン処理側で行い、JSONファイルの同時書き込みを避ける。
    """
    from concurrent.futures import ThreadPoolExecutor, as_completed

    say = progress or (lambda s: None)
    stats = {"saved": 0, "skipped": 0, "novehicle": 0, "notrain": 0, "error": 0, "stopped": False}
    unique = list(dict.fromkeys(trains))
    todo = []
    for train in unique:
        if skip_done and store.is_checked(train):
            stats["skipped"] += 1
        else:
            todo.append(train)

    if not todo:
        return stats

    workers = max(1, min(int(max_workers), len(todo)))

    def build_one(item):
        i, train = item
        if cancel and cancel():
            return i, train, None, None
        # Each task owns its in-memory Api cache; persistent cache stays shared and locked.
        task_api = Api(delay=api.delay, ttl=api.ttl, records=api.records)
        try:
            def prog(msg, i=i, train=train):
                say(f"一括照合 {i}/{len(unique)}  {train}: {msg}")
            result = build_diagram(task_api, train, max_days, boards, progress=prog)
            return i, train, result, None
        except Exception as exc:
            return i, train, None, exc

    futures = {}
    with ThreadPoolExecutor(max_workers=workers, thread_name_prefix="emu-check") as pool:
        for item in enumerate(todo, 1):
            if cancel and cancel():
                stats["stopped"] = True
                break
            futures[pool.submit(build_one, item)] = item

        for future in as_completed(futures):
            if cancel and cancel():
                stats["stopped"] = True
                for pending in futures:
                    pending.cancel()
            try:
                i, train, result, exc = future.result()
            except Exception as unexpected:
                stats["error"] += 1
                say(f"一括照合: 内部エラー {unexpected}")
                continue

            if result is None and exc is None:
                stats["stopped"] = True
                continue
            if isinstance(exc, (NoVehicleRecord, NotFound)):
                store.record_failure(train, exc, flush=False)
                stats["novehicle" if isinstance(exc, NoVehicleRecord) else "notrain"] += 1
            elif exc is not None:
                stats["error"] += 1
                say(f"一括照合 {train}: {exc}")
            else:
                store.save(result, store.find_similar(result), flush=False)
                stats["saved"] += 1
                if stats["saved"] % 10 == 0:
                    store.flush()

            say(f"一括照合 完了 {i}/{len(unique)}  [保存 {stats['saved']}・飛ばし {stats['skipped']}・"
                f"記録なし {stats['novehicle'] + stats['notrain']}・エラー {stats['error']}・{NET.text()}]")

    store.flush()
    return stats

def diagram_ends(legs: list[dict]) -> tuple[str, str]:
    """運用の出庫駅(最初の列車の発駅)と入庫駅(最後の列車の着駅)。駅が分かっているときだけ。"""
    real = [l for l in legs if l["kind"] != "gap"]
    return (real[0].get("from", ""), real[-1].get("to", "")) if real else ("", "")


def next_day_stats(store: "Store") -> dict:
    """運用ごとに、同じ車両が翌日どの運用に入ったかの実績。

    高速化の要点: 旧実装は各 chain の照合ごとに全運用の列車集合を作り直し、
    全運用を走査していた。列車→運用の逆引き索引を一度作り、候補運用だけを
    比較する。選択順位・一致率・partial 判定は Store.resolve と同じ。
    """
    with store.lock:
        chains = list(store.d["chains"].values())
        wins = {e: [(dt.date.fromisoformat(w["first"]), dt.date.fromisoformat(w["end"])) for w in wl]
                for e, wl in store.d["windows"].items()}
        diagrams = list(store.d["diagrams"].items())
        diagram_trains = {did: Store._trains(d["legs"]) for did, d in diagrams}

    # Preserve original diagram order for ties, as Store.resolve does.
    diagram_order = {did: i for i, (did, _) in enumerate(diagrams)}
    train_to_diagrams = defaultdict(list)
    for did, trains in diagram_trains.items():
        for train in trains:
            train_to_diagrams[train].append(did)

    def resolve_indexed(chain):
        trains = set(chain["trains"])
        if not trains:
            return chain["trains"][0] + "?", False
        candidates = set()
        for train in trains:
            candidates.update(train_to_diagrams.get(train, ()))
        best, best_inter = None, 0
        # A larger intersection always means a larger score because len(trains) is fixed.
        for did in sorted(candidates, key=diagram_order.__getitem__):
            inter = len(trains & diagram_trains[did])
            if inter > best_inter:
                best, best_inter = did, inter
        if best and best_inter / len(trains) >= 0.5:
            partial = (best_inter / len(diagram_trains[best]) < 0.8
                       or chain["edge"] or chain["progress"])
            return best, partial
        return chain["trains"][0] + "?", False

    by = defaultdict(dict)
    for c in chains:
        by[c["emu"]][dt.date.fromisoformat(c["day"])] = c
    stats = defaultdict(Counter)
    # Cache results for repeated identical train sequences; edge/progress only affects partial,
    # which this statistic intentionally ignores.
    resolved = {}
    def resolve_for_stats(c):
        key = tuple(sorted(set(c["trains"])))
        if key not in resolved:
            resolved[key] = resolve_indexed(c)[0]
        return resolved[key]

    for emu, days in by.items():
        for day, c in days.items():
            a = resolve_for_stats(c)
            if a.endswith("?"):
                continue
            nd = day + dt.timedelta(days=1)
            if nd in days:
                b = resolve_for_stats(days[nd])
            elif any(x <= nd <= y for x, y in wins.get(emu, [])):
                b = "記録なし"
            else:
                continue
            stats[a][b] += 1
    return {a: {"total": sum(c.values()), "next": c.most_common()} for a, c in stats.items()}


def next_day_map(store: "Store", boards: "BoardSet | None" = None) -> dict:
    """運用ごとの、出庫駅・入庫駅・翌日の運用。手動で決めた連携があればそれを、なければ実績でいちばん多い翌日の運用を使う。
    {運用ID: {"start","stable","stable_auto","next","source","stats","total"}}"""
    stats = next_day_stats(store)
    with store.lock:
        diagrams, links = dict(store.d["diagrams"]), dict(store.d["links"])
    out = {}
    for did, d in diagrams.items():
        legs = fill_stations(copy.deepcopy(d["legs"]), boards) if boards else d["legs"]
        start, auto = diagram_ends(legs)
        lk = links.get(did) or {}
        st = stats.get(did)
        nxt, src = "", ""
        if lk.get("next"):
            nxt, src = lk["next"], "手動"
        elif st:
            top = next((x for x in st["next"] if x[0] != "記録なし"), None)
            nxt, src = (top[0], f"実績 {top[1]}/{st['total']}") if top else ("記録なし", f"実績 {st['total']}/{st['total']}")
        out[did] = {"start": start, "stable": lk.get("stable") or auto, "stable_auto": auto, "next": nxt, "source": src,
                    "stats": st["next"] if st else [], "total": st["total"] if st else 0}
    return out


def link_candidates(store: "Store", boards: "BoardSet | None", did: str) -> list[str]:
    """入庫駅から始まる運用(翌日の運用の候補)。入庫駅と出庫駅が同じ運用を探す。"""
    m = next_day_map(store, boards)
    if did not in m or not m[did]["stable"]:
        return []
    return [b for b, x in m.items() if b != did and x["start"] == m[did]["stable"]]


def tomorrow_assignments(links: dict, preds: dict) -> dict:
    """今日の充当(運用ごとの車両)と、日をまたぐ連携から、明日の運用ごとの車両を予想する。
    {翌日の運用ID: {"emu", "from"(今日の運用), "conflict"}}。同じ運用に2つ以上が向かうときは conflict。"""
    ids = set(links)
    out = {}
    for a, m in links.items():
        pr = preds.get(a)
        nxt = (m.get("next") or "").replace("運用", "").strip()
        if not pr or not pr.get("emu") or nxt not in ids:
            continue
        if nxt in out:
            out[nxt]["conflict"] = True
            out[nxt]["from"] += f"・{a}"
        else:
            out[nxt] = {"emu": pr["emu"], "from": a, "conflict": False}
    return out


def _hmd(s):
    """'dHHMM'(日・時・分。日は繰り上がりの日数)-> (表示用の文字, 分)。"""
    s = str(s or "")
    if len(s) < 5 or not s[:5].isdigit():
        return "", None
    d, hh, mm = int(s[0]), int(s[1:3]), int(s[3:5])
    return f"{hh:02d}:{mm:02d}" + (f"(+{d})" if d else ""), d * 1440 + hh * 60 + mm


def parse_route(data: dict) -> dict:
    """route API の復号後のデータ -> 停車駅の一覧(サイトの時刻表と同じ見方)。"""
    stops = []
    for sec in data.get("sections") or []:
        for st in sec.get("stops") or []:
            a_txt, a_min = _hmd(st.get("arr"))
            d_txt, d_min = _hmd(st.get("dep"))
            stops.append({"name": st.get("name", ""), "lname": st.get("lname", ""), "kid": st.get("kid", ""),
                          "arr": a_txt, "dep": d_txt, "_a": a_min, "_d": d_min,
                          "travel": st.get("travel_time"), "section": sec.get("opid") or data.get("opid", "")})
    n = len(stops)
    for i, s in enumerate(stops):
        s["role"] = "始発" if i == 0 else "終着" if i == n - 1 else ""
        s["stay"] = (s["_d"] - s["_a"]) if 0 < i < n - 1 and s["_a"] is not None and s["_d"] is not None else None
        if i == 0:
            s["arr"] = ""            # 始発駅は着の時刻を出さない(サイトと同じ)
        if i == n - 1:
            s["dep"] = ""            # 終着駅は発の時刻を出さない
        s["travel_txt"] = hhmm(int(s["travel"])) if isinstance(s["travel"], (int, float)) and i >= 1 else ""
        del s["_a"], s["_d"]
    return {"opid": data.get("opid", ""), "service": data.get("service", ""), "stops": stops}


def get_route(train: str, boards: "BoardSet | None" = None, store: "Store | None" = None, fetch=None,
              force: bool = False) -> dict:
    """列車の全停車駅と着発時刻(api/route)。取得済みなら保存してある結果を返す。"""
    train = train.strip().upper()
    if store and not force:
        r = store.get_route(train)
        if r and _store_fresh(r, "route"):
            return r
    key = boards.route_key(train) if boards else f"CN/{train}"
    url = ROUTE_URL_TEMPLATE.format(route=urllib.parse.quote(key, safe=""))
    data = maybe_decode((fetch or (lambda u: fetch_cached(u, force=force)))(url))
    if not isinstance(data, dict) or not data.get("sections"):
        raise NotFound(f"列車 {train} の停車駅データがありません")
    r = parse_route(data)
    r["route"], r["fetched"] = key, dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    if store:
        store.put_route(train, r)
    return r


def _store_fresh(rec: dict, cat: str) -> bool:
    """保存してある解析結果が、設定の時間(取得間隔)以内か。保存しない設定・オフライン設定のときは常に新しいとみなす。"""
    if NET.cache is None or NET.settings.d["offline"]:
        return True
    try:
        t = dt.datetime.strptime(rec.get("fetched", ""), "%Y-%m-%d %H:%M")
    except ValueError:
        return True
    return (dt.datetime.now() - t).total_seconds() < NET.settings.hours(cat) * 3600


def search_stations(keyword: str, fetch=None) -> list[dict]:
    """駅名などで検索(api/search)し、駅(geo/<駅ID>)だけを返す。"""
    data = maybe_decode((fetch or fetch_cached)(SEARCH_URL_TEMPLATE.format(kw=urllib.parse.quote(keyword.strip()))))
    out = []
    for e in data if isinstance(data, list) else []:
        q = str(e.get("query", ""))
        kid = BoardSet.parse_kid(q)
        if kid and q.lstrip("/").startswith("geo"):
            out.append({"name": e.get("name", ""), "kid": kid, "query": q})
    return out


def parse_station_lines(data: dict) -> dict:
    """api/poi の応答 -> その駅を通る路線と、隣の駅。(画面側のコードと同じ読み方: exd[0].data.connection)"""
    exd = data.get("exd") or []
    d = (exd[0].get("data") if exd and isinstance(exd[0], dict) else None) or {}
    side = lambda items: [{"adj": (i.get("adj") or {}).get("name", ""), "adj_kid": (i.get("adj") or {}).get("kid", ""),
                           "dest": (i.get("dest") or {}).get("name", ""), "dest_kid": (i.get("dest") or {}).get("kid", ""),
                           "status": (i.get("dest") or {}).get("status", "")} for i in items or []]
    lines = [{"eid": c.get("eid", ""), "name": c.get("linename", ""), "color": c.get("linecolor", ""),
              "prev": side(c.get("prev")), "next": side(c.get("next"))} for c in d.get("connection") or []]
    return {"name": d.get("name") or data.get("name", ""), "lines": lines}


def get_station_lines(kid: str, store: "Store | None" = None, fetch=None, force: bool = False) -> dict:
    """駅を通る路線の一覧(api/poi)。取得済みなら保存してある結果を返す。"""
    if store and not force:
        r = store.get_cache("poi", kid)
        if r and _store_fresh(r, "poi"):
            return r
    data = maybe_decode((fetch or (lambda u: fetch_cached(u, force=force)))(POI_URL_TEMPLATE.format(kid=kid)))
    if not isinstance(data, dict):
        raise NotFound(f"駅 {kid[:8]} の情報がありません")
    r = parse_station_lines(data)
    r["fetched"] = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    if store:
        store.put_cache("poi", kid, r)
    return r


def _mile(v) -> str:
    """キロ程の表示。0 も出す(None のときだけ空)。"""
    return "" if v is None else str(v)


def parse_line(data: dict) -> dict:
    """api/feature の応答 -> 路線名と駅の一覧(駅ID・駅名・キロ程)。stations か diagram のどちらでも読む。"""
    d = data.get("data", data) if isinstance(data, dict) else {}
    out = []
    if d.get("stations"):
        for st in d["stations"]:
            out.append({"kid": st.get("kid") or "", "name": st.get("name", ""), "mileage": _mile(st.get("mileage"))})
    elif d.get("diagram"):
        for row in d["diagram"]:
            info = row[1] if len(row) > 1 and isinstance(row[1], dict) else None
            if info and info.get("station"):
                out.append({"kid": info.get("kid") or "", "name": info["station"],
                            "mileage": _mile(row[2] if len(row) > 2 else None)})
    return {"name": d.get("name", ""), "stations": out}


def parse_ids(text: str):
    """貼り付けた URL や ID から (種類, ID) を取り出す。…/rail/<ID> は路線("rail")、…/geo/<ID> は駅("geo")、
    32桁のIDだけなら種類は None。全角のかっこなどが付いていても読める。"""
    t = text or ""
    m = re.search(r"[0-9a-fA-F]{32}", t)
    if not m:
        return None, None
    kind = "rail" if "/rail/" in t else "geo" if "/geo/" in t else None
    return kind, m.group(0).lower()


def get_line(eid: str, store: "Store | None" = None, fetch=None, force: bool = False) -> dict:
    """路線の駅一覧(api/feature)。"""
    if store and not force:
        r = store.get_cache("rails", eid)
        if r and _store_fresh(r, "feature"):
            return r
    data = maybe_decode((fetch or (lambda u: fetch_cached(u, force=force)))(FEATURE_URL_TEMPLATE.format(eid=eid)))
    r = parse_line(data)
    if not r["stations"]:
        raise NotFound(f"路線 {eid[:8]} の駅一覧がありません")
    r["fetched"] = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    if store:
        store.put_cache("rails", eid, r)
    return r


def infer_train_lines(route: dict, store: "Store | None" = None, fetch=None, max_rounds: int = 4,
                      progress=None, cancel=None) -> dict:
    """列車の停車駅から、走っている路線を推測する。
    まだ路線が決まっていない最初と最後の停車駅を通る路線を候補にし、候補の路線の駅一覧と、列車の停車駅の
    重なりが最も大きい路線を順に選ぶ。"""
    say = progress or (lambda s: None)
    stops = route["stops"]
    n = len(stops)
    covered: set[int] = set()
    chosen, tried = [], {}
    for _ in range(max_rounds):
        rest = [i for i in range(n) if i not in covered]
        if not rest or (cancel and cancel()):
            break
        cand = {}
        for i in {rest[0], rest[-1]}:
            kid = stops[i]["kid"]
            if not kid:
                continue
            say(f"{stops[i]['name']} の路線を調べています…")
            try:
                for ln in get_station_lines(kid, store, fetch)["lines"]:
                    if ln["eid"]:
                        cand[ln["eid"]] = ln["name"]
            except ApiError:
                continue
        best = None
        for eid, name in cand.items():
            if eid not in tried:
                say(f"路線 {name} の駅を調べています…")
                try:
                    tried[eid] = get_line(eid, store, fetch)
                except ApiError:
                    tried[eid] = {"name": name, "stations": []}
            line = tried[eid]
            kids = {x["kid"] for x in line["stations"] if x["kid"]}
            names = {x["name"] for x in line["stations"]}
            hit = {i for i, st in enumerate(stops) if (st["kid"] and st["kid"] in kids) or (not st["kid"] and st["name"] in names)}
            gain = hit - covered
            if gain and (best is None or (len(gain), len(hit)) > (len(best[2]), len(best[3]))):
                best = (eid, line.get("name") or name, gain, hit)
        if not best:
            break
        eid, name, gain, hit = best
        covered |= hit
        idx = sorted(hit)
        chosen.append({"eid": eid, "name": name, "stops": [stops[i]["name"] for i in idx], "first": idx[0], "last": idx[-1]})
    chosen.sort(key=lambda c: c["first"])
    return {"lines": chosen, "uncovered": [stops[i]["name"] for i in range(n) if i not in covered]}


def today_record(api: Api, train: str, today: dt.date):
    """その列車の、今日(運用日)の充当記録。まだ走っていなければ None。"""
    try:
        hist = api.train(train, max_age=NET.settings.hours("train_today")) if isinstance(api, Api) else api.train(train)
    except NotFound:
        return None
    for r in reversed(hist):
        d = service_day(r["date"])
        if d == today:
            return r
        if d < today:
            break
    return None


def build_prediction(diagram: dict, recs: dict, today: dt.date) -> dict:
    """運用の中で、今日すでに充当記録のある列車から、記録のない列車の車両を推定する。
    同じ運用の列車は、その日は同じ車両が走る。記録のある列車のうち、前にある(走り終えた)列車を優先する。"""
    legs = [l for l in diagram["legs"] if l["kind"] != "gap"]
    order = [l["train"] for l in legs]
    est = {l["train"] for l in legs if l["kind"] == "est"}
    done = [t for t in order if t in recs]
    src = [t for t in done if t not in est] or done          # 「推定」の列車は根拠にしない(ほかになければ使う)
    votes = Counter(recs[t]["emu"] for t in src)
    per = {}
    for i, t in enumerate(order):
        if t in recs:
            per[t] = {"emu": recs[t]["emu"], "kind": "確定", "src": t, "time": recs[t]["date"].strftime("%H:%M")}
        elif src:
            before = [x for x in src if order.index(x) < i]
            pick = before[-1] if before else [x for x in src if order.index(x) > i][0]
            per[t] = {"emu": recs[pick]["emu"], "kind": "推定", "src": pick, "time": recs[pick]["date"].strftime("%H:%M"),
                      "agree": votes[recs[pick]["emu"]], "conflict": len(votes) > 1}
        else:
            per[t] = {"emu": None, "kind": "不明"}
    nxt = next((t for t in order if t not in recs), None)
    rec_of = {l["train"]: l.get("rec", "") for l in legs}
    return {"id": diagram["id"], "name": diagram["name"], "day": today.isoformat(),
            "emu": votes.most_common(1)[0][0] if votes else None, "votes": dict(votes), "conflict": len(votes) > 1,
            "done": done, "total": len(order), "next": nxt, "next_time": rec_of.get(nxt, "") if nxt else "",
            "evidence": [{"train": t, "emu": recs[t]["emu"], "time": recs[t]["date"].strftime("%H:%M")} for t in done],
            "per_train": per, "made": dt.datetime.now().strftime("%Y-%m-%d %H:%M")}


def predict_diagram_today(api: Api, diagram: dict, today: dt.date | None = None, progress=None, cancel=None) -> dict:
    today = today or china_today()
    recs = {}
    for l in diagram["legs"]:
        if l["kind"] == "gap":
            continue
        if cancel and cancel():
            break
        if progress:
            progress(f"{diagram['name']}  {l['train']}")
        r = today_record(api, l["train"], today)
        if r:
            recs[l["train"]] = r
    return build_prediction(diagram, recs, today)


def prediction_text(p: dict | None) -> str:
    """本日の充当(列車ごとの推定結果)を、表示用の文字にする。"""
    if not p:
        return ""
    if p["kind"] == "確定":
        return f"{p['emu']} (確定 {p['time']})"
    if p["kind"] == "推定":
        return f"{p['emu']} (推定: {p['src']} {p['time']}より" + ("・競合あり" if p.get("conflict") else "") + ")"
    return "不明(本日の記録なし)"


def vehicle_history(api: Api, emu: str, store: "Store | None" = None) -> dict:
    """車両1両の日別の運用。保存済みの運用に当てはまればその名前、なければ「始発の列車番号?」。
    これまでに取得してためた記録をすべて使う。記録のない日は、取得範囲の内なら「記録なし」、外なら「未取得」。"""
    emu = emu_label(emu)
    today = china_today()
    hist = api.emu(emu)
    cov = (api.coverage(emu) if hasattr(api, "coverage") else None) or None
    chains = chains_from_history(hist, today, cov)
    if not chains:
        raise NotFound(f"車両 {emu} の記録がありません")
    first, last = min(chains), max(max(chains), today - dt.timedelta(days=1))
    covered = (lambda d: any(a <= d <= b for a, b in cov)) if cov else (lambda d: True)
    rows, day = [], last
    while day >= first:
        c = chains.get(day)
        if c is None:
            lab = "記録なし" if covered(day) else "未取得"
            rows.append({"day": day.isoformat(), "emu": emu, "label": lab, "state": lab if lab == "記録なし" else "取得範囲の外",
                         "trains": [], "first": "", "last": "", "known": False})
        else:
            label, partial = store.resolve(c) if store else (c["trains"][0] + "?", False)
            state = ("取得範囲の端" if c["edge"] else "進行中" if c["progress"] else "一部のみ" if partial else "")
            rows.append({"day": c["day"], "emu": emu, "label": label, "state": state, "trains": c["trains"],
                         "first": hhmm(c["mins"][0]), "last": hhmm(c["mins"][-1]), "known": not label.endswith("?")})
        day -= dt.timedelta(days=1)
    wins = ([{"first": a.isoformat(), "end": b.isoformat()} for a, b in cov] if cov else
            [{"first": first.isoformat(), "end": last.isoformat()}])
    return {"emu": emu, "rows": rows,
            "chains": {f"{emu}|{c['day']}": c for c in chains.values()}, "windows": {emu: wins}}


# ----------------------------------------------------------------- Excel出力
def export_excel(store: Store, path: str, boards: "BoardSet | None" = None, days: int | None = None,
                 cache: "Cache | None" = None):
    from openpyxl import Workbook
    from openpyxl.comments import Comment
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as L

    FN, BLUE = "Arial", "0000FF"
    if cache is not None:
        store.import_records(cache)           # 保存データにためた車両の記録(古い分も)を取り込む
    if days is None:
        days = int(NET.settings.d.get("excel_days", 31))

    def font(bold=False, color="000000", italic=False):
        return Font(name=FN, size=10, bold=bold, color=color, italic=italic)

    hdr = PatternFill("solid", fgColor="D9D9D9")
    gapf = PatternFill("solid", fgColor="FFF2CC")
    estf = PatternFill("solid", fgColor="FCE4D6")
    center = Alignment(horizontal="center", vertical="center")
    left = Alignment(horizontal="left", vertical="center")
    line = Border(bottom=Side(style="thin", color="808080"))

    diagrams = sorted(store.d["diagrams"].values(),
                      key=lambda d: (next((l["rec_min"] for l in d["legs"] if l["kind"] != "gap"), 0), d["id"]))
    if not diagrams:
        raise ValueError("保存済みの運用がありません")
    filled = {}
    for d in diagrams:                        # 最新の発着表で駅を埋め、欠落(?)を判定し直す
        legs = copy.deepcopy(d["legs"])
        filled[d["id"]] = fill_stations(legs, boards) if boards else legs
    NB = max(len(v) for v in filled.values())
    nd = next_day_map(store, boards)

    # --- 車両×日 の表を先に作る(運用表の出現数が参照する)
    cells, vehicles, dmin, dmax = {}, set(), None, None
    for key, ch in store.d["chains"].items():
        label, partial = store.resolve(ch)
        day = dt.date.fromisoformat(ch["day"])
        cells[(ch["emu"], day)] = label + ("*" if partial else "")
        vehicles.add(ch["emu"])
    for emu, wl in store.d["windows"].items():
        if emu in vehicles:
            for w in wl:
                a, b = dt.date.fromisoformat(w["first"]), dt.date.fromisoformat(w["end"])
                dmin = a if dmin is None else min(dmin, a)
                dmax = b if dmax is None else max(dmax, b)
    for (emu, day) in cells:
        dmin = day if dmin is None else min(dmin, day)
        dmax = day if dmax is None else max(dmax, day)
    if days and days > 0 and dmax and dmin and (dmax - dmin).days >= days:
        dmin = dmax - dt.timedelta(days=days - 1)          # 設定の日数だけ(0 なら、記録のあるすべての日)
    dates = [dmin + dt.timedelta(days=i) for i in range((dmax - dmin).days + 1)] if dmin else []
    vlist = sorted(vehicles)

    wb = Workbook()
    ws = wb.active
    ws.title = "運用表"
    ws.cell(1, 1, "運用")
    for k in range(NB):
        for j, t in enumerate(["駅", "発時刻", "列車番号", "到着時刻"]):
            ws.cell(1, 2 + 4 * k + j, t)
    cfin = 2 + 4 * NB
    ws.cell(1, cfin, "駅")
    for j, t in enumerate(["確認本数", "推定", "欠落?", "表内出現数", "出庫駅", "入庫駅", "翌日の運用", "ノート", "参考"]):
        ws.cell(1, cfin + 1 + j, t)
    for c in range(1, cfin + 10):
        x = ws.cell(1, c)
        x.font, x.fill, x.alignment, x.border = font(True), hdr, center, line
    first_t, last_t = L(4), L(4 + 4 * (NB - 1))
    vlast_col = L(1 + max(len(dates), 1))
    vrange = f"'車両運用'!$B$2:${vlast_col}${max(len(vlist), 1) + 1}"

    def tval(s):
        h, m = map(int, s.split(":"))
        return dt.time(h % 24, m)

    for i, d in enumerate(diagrams):
        r = 2 + i
        d = dict(d, legs=filled[d["id"]])
        a = ws.cell(r, 1, d["name"])
        a.font, a.alignment = font(True, BLUE), left
        last = None
        for k, lg in enumerate(d["legs"]):
            c0 = 2 + 4 * k
            vals = [lg.get("from") or None, tval(lg["dep"]) if lg.get("dep") else None,
                    "(欠落?)" if lg["kind"] == "gap" else (lg["train"] + (" (推定)" if lg["kind"] == "est" else "")),
                    tval(lg["rec"]) if lg.get("rec") else None]
            for j, v in enumerate(vals):
                x = ws.cell(r, c0 + j, v)
                x.font, x.alignment = font(color=BLUE), center
                if j in (1, 3) and v is not None:
                    x.number_format = "h:mm"
                if lg["kind"] == "gap":
                    x.fill = gapf
                if lg["kind"] == "est" and j == 2:
                    x.fill = estf
            last = lg
        if last and last["kind"] != "gap" and last.get("to"):
            x = ws.cell(r, cfin, last["to"])
            x.font, x.alignment = font(color=BLUE), center
        rng = f"${first_t}{r}:${last_t}{r}"
        mod = f"--(MOD(COLUMN({rng})-COLUMN(${first_t}{r}),4)=0)"
        ws.cell(r, cfin + 1, f'=SUMPRODUCT({mod},--({rng}<>""),--(LEFT({rng},1)<>"("),--ISERROR(SEARCH("推定",{rng})))')
        ws.cell(r, cfin + 2, f'=SUMPRODUCT({mod},--ISNUMBER(SEARCH("推定",{rng})))')
        ws.cell(r, cfin + 3, f'=SUMPRODUCT({mod},--({rng}="(欠落?)"))')
        ws.cell(r, cfin + 4, f'=COUNTIF({vrange},SUBSTITUTE($A{r},"運用","")&"*")')
        for j in range(1, 5):
            ws.cell(r, cfin + j).font, ws.cell(r, cfin + j).alignment = font(), center
        info = nd.get(d["id"], {})
        nt = store.get_note("diagram", d["id"])
        vals = [info.get("start", ""), info.get("stable", ""),
                (info.get("next", "") + (f" ({info['source']})" if info.get("source") else "")),
                nt["text"].replace("\n", " / ") if nt else "", d.get("note", "")]
        for j, v in enumerate(vals):
            c = ws.cell(r, cfin + 5 + j, v)
            c.font, c.alignment = font(color=BLUE), left if j >= 3 else center
    ws.freeze_panes = "B2"
    ws.column_dimensions["A"].width = 12
    for k in range(NB):
        for j, w in enumerate([9, 7, 14, 8]):
            ws.column_dimensions[L(2 + 4 * k + j)].width = w
    for j in range(0, 5):
        ws.column_dimensions[L(cfin + j)].width = 9
    for j, w in enumerate([10, 10, 22, 40, 90]):
        ws.column_dimensions[L(cfin + 5 + j)].width = w
    ws.cell(1, cfin + 4).comment = Comment("車両運用シートの表内で、この運用名(「運用」を除く)で始まるセルの数。", "emu_core")

    # --- 車両運用
    wv = wb.create_sheet("車両運用")
    wv.cell(1, 1, "車両")
    for j, d in enumerate(dates):
        wv.cell(1, 2 + j, f"{d.month}/{d.day:02d}({WEEK[d.weekday()]})")
    for c in range(1, 2 + max(len(dates), 1)):
        x = wv.cell(1, c)
        x.font, x.fill, x.alignment, x.border = font(True), hdr, center, line
    for i, emu in enumerate(vlist):
        r = 2 + i
        a = wv.cell(r, 1, emu)
        a.font, a.alignment = font(True, BLUE), left
        ivs = [(dt.date.fromisoformat(w["first"]), dt.date.fromisoformat(w["end"])) for w in store.d["windows"].get(emu, [])]
        for j, d in enumerate(dates):
            v = cells.get((emu, d))
            if v is None and any(a <= d <= b for a, b in ivs):
                v = "記録なし"
            x = wv.cell(r, 2 + j, v)
            x.font, x.alignment = font(color=BLUE), center
    wv.freeze_panes = "B2"
    wv.column_dimensions["A"].width = 14
    for j in range(len(dates)):
        wv.column_dimensions[L(2 + j)].width = 11
    if vlist and dates:
        area = f"B2:{L(1 + len(dates))}{len(vlist) + 1}"
        occ = Counter(v.rstrip("*") for v in cells.values() if not v.rstrip("*").endswith("?"))
        top = [k for k, _ in occ.most_common(6)]
        pal = ["DDEBF7", "E2EFDA", "FFF2CC", "E4DFEC", "D9F2F0", "FCE4D6"]
        for key, col in zip(top, pal):
            f = f'OR(B2="{key}",B2="{key}*")'
            wv.conditional_formatting.add(area, FormulaRule(formula=[f], fill=PatternFill("solid", bgColor=col, fgColor=col)))
        wv.conditional_formatting.add(area, FormulaRule(formula=['B2="記録なし"'], fill=PatternFill("solid", bgColor="F2F2F2", fgColor="F2F2F2"), font=Font(name=FN, color="808080")))
        notes = ["* = 車両履歴の一部だけ(欠落・途中・取得範囲の端)　? = まだ保存していない運用(始発として記録された列車の番号)",
                 "記録なし = 取得した期間内に記録がない日　空欄 = 取得範囲の外",
                 "色は多く出た運用の上位6つ"]
        for i, t in enumerate(notes):
            c = wv.cell(len(vlist) + 3 + i, 1, t)
            c.font = font(italic=True, color="595959")

    # --- 凡例
    wl = wb.create_sheet("凡例・出典")
    wl.column_dimensions["A"].width = 22
    wl.column_dimensions["B"].width = 110
    rows = [("中国EMU 運用表の凡例", None), ("", None),
            ("運用表", "1行が1運用。「駅・発時刻・列車番号・到着時刻」の4列が1本分。青い文字は入力、黒い文字は数式。"),
            ("車両運用", "1行が1車両、1列が1日。セルにはその日の運用名(始発列車の番号)。"),
            ("(欠落?)", "前の列車の着駅と、次の列車の発駅が違う箇所(間を走る列車が記録にありません)。駅が発着表で分かる列車どうしで判定します。"),
            ("○○ (推定)", "複数日調べて1日しか出なかった列車。入るかどうかは未確定です。"),
            ("駅", "その列車を出る駅。直前の列車の着駅にもなります(欠落の列の駅は、前の列車の着駅)。"),
            ("到着時刻", "api.rail.re の記録時刻(終点の到着時刻とほぼ一致)。"),
            ("発時刻・行先", "発車表にある列車だけ記入。発車表は更新時期が古い場合があります。"),
            ("出庫駅・入庫駅", "運用の最初の列車の発駅・最後の列車の着駅(「入庫駅」は、ノート・連携で決めた入庫駅があればそれ)。"),
            ("翌日の運用", "手動で決めた連携、なければ、同じ車両が翌日に入った運用の実績(多いもの)。カッコ内は、手動か、実績の回数です。"),
            ("車両運用の期間", f"最新の日から{days}日分(設定で変更。0 = 記録のあるすべての日)。保存データにためた古い記録も取り込みます。" if days else "記録のあるすべての日。保存データにためた古い記録も取り込みます。"),
            ("出典", "api.rail.re/train/・/emu/(各車両は直近30件だけ返りますが、取り直すたびにためています)。出力日: " + dt.date.today().isoformat())]
    for i, (a, b) in enumerate(rows, 1):
        x = wl.cell(i, 1, a)
        x.font = font(bold=(i == 1))
        if b:
            y = wl.cell(i, 2, b)
            y.font, y.alignment = font(), Alignment(wrap_text=True, vertical="top")
    # --- ノート(運用・列車・車両)
    if store.d["notes"]:
        wn = wb.create_sheet("ノート")
        for j, t in enumerate(["種類", "対象", "ノート", "更新"]):
            x = wn.cell(1, 1 + j, t)
            x.font, x.fill, x.alignment, x.border = font(True), hdr, center, line
        kinds = {"diagram": "運用", "train": "列車", "vehicle": "車両"}
        for i, (key, rec) in enumerate(sorted(store.d["notes"].items()), 2):
            kind, _, ident = key.partition(":")
            for j, v in enumerate([kinds.get(kind, kind), ident, rec["text"], rec.get("updated", "")]):
                c = wn.cell(i, 1 + j, v)
                c.font, c.alignment = font(color=BLUE), Alignment(wrap_text=True, vertical="top")
        for col, w in zip("ABCD", (8, 18, 100, 16)):
            wn.column_dimensions[col].width = w
        wn.freeze_panes = "A2"
    wb.save(path)


# ----------------------------------------------------------------- コマンドライン
def print_result(res: dict):
    print(f"{res['name']}  ({res['m']}日分 / 検索: {res['query']})")
    for i, lg in enumerate(res["legs"], 1):
        mark = {"gap": " (欠落?)", "est": " (推定)", "ok": ""}[lg["kind"]]
        print(f"{i:>2} {lg['train'] or '----':<7} {lg.get('from',''):<4} {lg.get('dep',''):<5} → "
              f"{lg.get('to',''):<4} {lg['rec']:<5} {lg['n']}/{res['m']}{mark}")
    print(res["note"])


def main(argv=None):
    here = os.path.dirname(os.path.abspath(__file__))
    ap = argparse.ArgumentParser()
    ap.add_argument("train", nargs="?")
    ap.add_argument("--days", type=int, default=10)
    ap.add_argument("--save", action="store_true")
    ap.add_argument("--export")
    ap.add_argument("--vehicle")
    ap.add_argument("--route")
    ap.add_argument("--today", action="store_true")
    ap.add_argument("--offline", action="store_true", help="保存データだけを使う(通信しない)")
    ap.add_argument("--excel-days", type=int, help="Excelの車両運用に出す日数(0=すべて)")
    ap.add_argument("--cache-stats", action="store_true", help="保存データの件数を表示")
    ap.add_argument("--data", default=os.path.join(here, "emu_data.json"))
    ap.add_argument("--boards", default=os.path.join(here, "boards.json"))
    ap.add_argument("--board", default=os.path.join(here, "departure_board.json"))   # 旧版のファイル
    a = ap.parse_args(argv)
    NET.configure(os.path.join(here, "http_cache.sqlite"), os.path.join(here, "settings.json"))
    if a.offline:
        NET.settings.d["offline"] = True
    api = Api(records=NET.cache)
    if a.cache_stats:
        print(NET.cache.stats())
    store = Store(a.data)
    boards = BoardSet.load(a.boards, a.board)
    if a.train:
        res = build_diagram(api, a.train, a.days, boards, progress=print)
        print_result(res)
        if a.save:
            print("保存:", store.save(res, store.find_similar(res)))
    if a.vehicle:
        v = vehicle_history(api, a.vehicle, store)
        for r in v["rows"]:
            print(f"{r['day']}  {r['label']:<8} {r['state']:<8} {r['first']:<5}-{r['last']:<5} {' → '.join(r['trains'])}")
    if a.today:
        for d in list(store.d["diagrams"].values()):
            pr = predict_diagram_today(api, d)
            print(f"{d['name']:<10} {pr['emu'] or '—':<12} {len(pr['done'])}/{pr['total']}本走行済み  次: {pr['next'] or '—'} {pr['next_time']}"
                  + ("  【競合あり】" if pr["conflict"] else ""))
    if a.route:
        r = get_route(a.route, boards, store, force=True)
        print(f"{r['opid']}  {r['service']}")
        for i, x in enumerate(r["stops"]):
            print(f"{i:>2} {x['name']:<8} 着 {x['arr']:<9} 発 {x['dep']:<9} 停車 {x['stay'] if x['stay'] is not None else '':<3} 所要 {x['travel_txt']}")
    if a.export:
        export_excel(store, a.export, boards, days=a.excel_days, cache=NET.cache)
        print("出力:", a.export)


if __name__ == "__main__":
    main()
