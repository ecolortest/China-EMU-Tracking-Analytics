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
import csv
import datetime as dt
import io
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
import i18n
from i18n import tl, tlx, data_locale
from collections import Counter, defaultdict
from pathlib import Path
import html as _html

API_BASE = "https://api.rail.re"
# 発車表。{kid} に駅ID(32桁)が入る。駅IDは発車表の hash に載っている
# stationroute = その駅に発着する全列車(始発駅・終着駅・着時刻つき)。cn7extdeparture = その駅を出る列車だけ
STATIONROUTE_URL_TEMPLATE = "http://cnrail.geogv.org/api/stationroute/{kid}?locale={loc}"
DEPARTURE_URL_TEMPLATE = "http://cnrail.geogv.org/api/cn7extdeparture/{kid}?locale={loc}"
DEFAULT_KID = "4bd95f58a8d643968576c31bbb72184d"   # 深圳
DEPARTURE_URL = DEPARTURE_URL_TEMPLATE.format(kid=DEFAULT_KID, loc=data_locale())
ROUTE_URL_TEMPLATE = "http://cnrail.geogv.org/api/route/{route}?locale={loc}"      # route = CN%2FC9108 のように符号化
SEARCH_URL_TEMPLATE = "http://cnrail.geogv.org/api/search?keyword={kw}"
POI_URL_TEMPLATE = "http://cnrail.geogv.org/api/poi/{kid}?locale={loc}"           # 駅の情報(路線・隣駅)。駅IDで引く
FEATURE_URL_TEMPLATE = "http://cnrail.geogv.org/api/feature/{eid}?locale={loc}"   # 路線の情報(駅の一覧)。路線IDで引く

def cn_url(template: str, **kw) -> str:
    """cnrail.geogv.org のURLを作る。locale(jajp / enus)は、いまの表示言語に合わせる。"""
    return template.format(loc=data_locale(), **kw)


CUTOFF_HOURS = 3      # 03:00より前の記録は前日の運用日として扱う(深夜にまたがる運用用)
EST_MIN_DAYS = 3      # この日数以上調べて、1日しか出ない列車は「推定」にする
def weekday_name(day: dt.date) -> str:
    """曜日の表示(月〜日 / Mon–Sun)。"""
    return (tlx("曜日", "月"), tlx("曜日", "火"), tlx("曜日", "水"), tlx("曜日", "木"), tlx("曜日", "金"), tlx("曜日", "土"), tlx("曜日", "日"))[day.weekday()]
TYPE_NAMES = {"C": tl("城際"), "G": tl("高速"), "D": tl("動車"), "Z": tl("直特"), "T": tl("特快"), "K": tl("快速"), "S": tl("市域"), "Y": tl("旅游")}


def natural_key(s: str) -> tuple:
    """運用・列車番号の並び順。英字は五十音順(ABC順)、数字は大きさ順: C1, C2, … C10, … D1, D2, …(文字列順の C1, C10, C2 にしない)。
    数字だけの列車(普通列車)は、英字の列車のあとに並べる。"""
    parts = re.findall(r"\d+|\D+", str(s or ""))
    return tuple((1, int(t), "") if t.isdigit() else (0, 0, t.casefold()) for t in parts)


def diagram_name(did: str) -> str:
    """運用ID(最初の列車の番号)から、表示名を作る。例: G3 -> G3運用 / G3 diagram。"""
    return tl("{did}運用", did=did)


def diagram_id(name: str) -> str:
    """表示名から運用IDを取り出す。どの言語の表示名でも読める(保存してある名前が、別の言語で作ったものでも)。
    表示名の形でなければ、そのまま返す。"""
    s = (name or "").strip()
    for tpl in i18n.all_translations("{did}運用"):
        pre, _, suf = tpl.partition("{did}")
        m = re.fullmatch(re.escape(pre) + r"(.+?)" + re.escape(suf), s)
        if m:
            return m.group(1).strip()
    return s


def train_type(train: str) -> str:
    """列車番号の頭の英字(C・G・Dなど)。数字だけの列車は「普」。"""
    m = re.match(r"[A-Za-z]+", train or "")
    return m.group(0).upper() if m else tl("普")


def train_type_name(train: str) -> str:
    t = train_type(train)
    return f"{t} {TYPE_NAMES.get(t, tl('普速') if t == tl('普') else '')}".strip()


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
        raise ApiError(tl("通信エラー: {e}", e=e))
    except ValueError:
        raise ApiError(tl("JSONを読めません: {url}", url=url))


def http_text(url: str, timeout: int = 20) -> str:
    """HTMLなど、JSONでないページの本文を文字列で返す(車両データベースのサイト用)。"""
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 emu-diagram-tool", "Accept": "text/html,*/*",
                                               "Accept-Language": "zh-CN,zh;q=0.9,ja;q=0.5", "Referer": "https://emu.passearch.info/"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            raw = r.read()
            m = re.search(rb"charset\s*=\s*[\"']?([\w-]+)", (r.headers.get("Content-Type") or "").encode() + raw[:2048], re.I)
            for enc in dict.fromkeys([(m.group(1).decode() if m else "utf-8"), "utf-8", "gb18030"]):
                try:
                    return raw.decode(enc)
                except (UnicodeDecodeError, LookupError):
                    continue
            return raw.decode("utf-8", "replace")
    except urllib.error.HTTPError as e:
        if e.code == 404:
            raise NotFound(url)
        raise ApiError(f"HTTP {e.code}: {url}")
    except (urllib.error.URLError, TimeoutError, OSError) as e:
        raise ApiError(tl("通信エラー: {e}", e=e))


def decode_so(s: str):
    """cnrail.geogv.org の応答が文字列のときの復号。サイトのJS(モジュール6185の so)と同じ。
    先頭の1文字の番号 = 鍵の長さ n、続く n 文字 = 鍵。残りの各文字から、鍵の文字を順に繰り返し引く。
    JSは UTF-16 のコード単位で処理するので、ここでもコード単位で処理する。"""
    b = s.encode("utf-16-le", "surrogatepass")
    u = struct.unpack("<%dH" % (len(b) // 2), b)
    if not u or u[0] == 0 or len(u) < 1 + u[0]:
        raise ValueError(tl("符号化された文字列の形式が違います"))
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
            raise ApiError(tl("応答の復号に失敗しました: {e}", e=e))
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
    return service_day(dt.datetime.now(dt.timezone(dt.timedelta(hours=8))))      # 中国の時刻(UTC+8)で数える


def emu_label(no: str) -> str:
    """車両の名前をそろえる。CRH1A1011 -> CRH1A-1011。車型の中のハイフンは取る(最後の番号の前の1つだけ残す):
    CR400BF-Z-5001 -> CR400BFZ-5001(api.rail.re の CR400BFZ5001 と同じ車両として扱う)。"""
    no = s0 = (no or "").strip().upper()
    if "-" in no:
        m = re.match(r"^(.*?)-+(\d+)$", no)
        if m and m.group(1).replace("-", ""):
            return f"{m.group(1).replace('-', '')}-{m.group(2)}"
        no = no.replace("-", "")                            # CR400BF-Z5001 のように、番号の前にハイフンがないとき
        m = re.match(r"^(.*?)(\d{4})$", no)
        return f"{m.group(1)}-{m.group(2)}" if m and m.group(1) else s0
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
    "lang": "ja",                # 表示言語(ja / en)。変えたあと、アプリを再起動すると反映される(i18n.py が起動時に読む)
    # 取得から何時間たったら、URLから取り直してよいか(0 = いつも取り直す)
    "max_age_hours": {"train": 1.0, "train_today": 0.25, "emu": 1.0, "board": 24.0, "route": 168.0,
                      "poi": 720.0, "feature": 720.0, "search": 720.0, "vehicledb": 168.0, "other": 24.0},
    "excel_days": 31,            # Excelの「車両運用」に出す日数(最新の日から数える。0 = 記録のあるすべての日)
    "depot_share": 0.6,          # 所属(原則)とみなす割合: 所属が分かる充当のうち、いちばん多い所属がこの割合以上
    "depot_min": 3,              # 所属(原則)を判定するのに必要な、所属が分かる充当の最小件数
    "batch_workers": 4,          # 一括照合で、並行して照合する列車の数(通信の間隔は、interval で全体に守られる)
    "interval": 0.3,             # 通信と通信の間を、最低これだけ(秒)あける
    "offline": False,            # True: 保存データだけを使う(通信しない)
    "always_network": False,     # True: 保存データがあっても、いつも通信する
}
CATEGORY_LABELS = {
    "train": tl("列車の充当履歴(api.rail.re/train)"), "train_today": tl("本日の充当の推定に使う列車の充当履歴"),
    "emu": tl("車両の履歴(api.rail.re/emu)"), "board": tl("発着表・発車表(駅ごと)"), "route": tl("列車の停車駅(route)"),
    "poi": tl("駅の路線情報(poi)"), "feature": tl("路線の駅一覧(feature)"), "search": tl("駅名の検索"), "vehicledb": tl("車両データベースのサイト(emu.passearch.info)"), "other": tl("その他"),
}


def url_category(url: str) -> str:
    for key, cat in (("api.rail.re/train/", "train"), ("api.rail.re/emu/", "emu"), ("/api/stationroute/", "board"),
                     ("/api/cn7extdeparture/", "board"), ("/api/route/", "route"), ("/api/poi/", "poi"),
                     ("/api/feature/", "feature"), ("/api/search", "search"), ("emu.passearch.info", "vehicledb")):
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

    def __init__(self, path: str = ":memory:", readonly: bool = False):
        self.path = path
        self.lock = threading.RLock()
        if readonly:                                  # 別のプロセスが、書き込んでいる最中のファイルを、読むだけで開く(表の作成・統合もしない)
            self.db = sqlite3.connect(Path(path).resolve().as_uri() + "?mode=ro", uri=True, timeout=30, check_same_thread=False)
            return
        self.db = sqlite3.connect(path, check_same_thread=False)
        with self.lock:
            self.db.executescript("""
              CREATE TABLE IF NOT EXISTS http(url TEXT PRIMARY KEY, fetched REAL NOT NULL, status INTEGER NOT NULL, body TEXT);
              CREATE TABLE IF NOT EXISTS emu_rec(emu TEXT, date TEXT, train TEXT, PRIMARY KEY(emu, date, train));
              CREATE TABLE IF NOT EXISTS train_rec(train TEXT, date TEXT, emu TEXT, PRIMARY KEY(train, date, emu));
              CREATE TABLE IF NOT EXISTS cov(emu TEXT, start TEXT, end TEXT, PRIMARY KEY(emu, start));
            """)
            self.db.commit()
            self._merge_emu_names()

    def _merge_emu_names(self):
        """車型にハイフンの入った旧表記の車両名(CR400BF-Z-5001)を、そろえた名前(CR400BFZ-5001)に統合する。"""
        olds = {e for (e,) in self.db.execute("SELECT DISTINCT emu FROM emu_rec WHERE emu LIKE '%-%-%' "
                                              "UNION SELECT DISTINCT emu FROM train_rec WHERE emu LIKE '%-%-%' "
                                              "UNION SELECT DISTINCT emu FROM cov WHERE emu LIKE '%-%-%'").fetchall()}
        olds = {e for e in olds if emu_label(e) != e}
        if not olds:
            return
        for old in olds:
            new = emu_label(old)
            self.db.execute("INSERT OR IGNORE INTO emu_rec(emu, date, train) SELECT ?, date, train FROM emu_rec WHERE emu=?", (new, old))
            self.db.execute("DELETE FROM emu_rec WHERE emu=?", (old,))
            self.db.execute("INSERT OR IGNORE INTO train_rec(train, date, emu) SELECT train, date, ? FROM train_rec WHERE emu=?", (new, old))
            self.db.execute("DELETE FROM train_rec WHERE emu=?", (old,))
            iv = [(dt.date.fromisoformat(a), dt.date.fromisoformat(b)) for a, b in
                  self.db.execute("SELECT start, end FROM cov WHERE emu IN (?, ?)", (old, new)).fetchall()]
            self.db.execute("DELETE FROM cov WHERE emu IN (?, ?)", (old, new))
            self.db.executemany("INSERT INTO cov(emu, start, end) VALUES (?,?,?)",
                                [(new, a.isoformat(), b.isoformat()) for a, b in merge_date_intervals(iv)])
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

    def train_latest(self) -> dict:
        """列車ごとの、いちばん新しい充当の記録。{列車: (日時の文字, 車両)}。同じ時刻に複数の車両(重連)なら、「・」でつなぐ。"""
        with self.lock:
            rs = self.db.execute("SELECT t.train, t.date, t.emu FROM train_rec t JOIN "
                                 "(SELECT train, MAX(date) AS d FROM train_rec GROUP BY train) m ON t.train=m.train AND t.date=m.d "
                                 "ORDER BY t.train, t.emu").fetchall()
        out = {}
        for train, date, emu in rs:
            out[train] = (date, (out[train][1] + tl("・") + emu) if train in out else emu)
        return out

    def train_emu_counts(self) -> list[tuple]:
        """(列車, 車両, 日数) の一覧。列車の充当履歴(train_rec)にためた全部。"""
        with self.lock:
            return self.db.execute("SELECT train, emu, COUNT(*) FROM train_rec GROUP BY train, emu").fetchall()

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
        return tl("通信{0}回・保存データ{1}回", self.stats['net'], self.stats['cache']) + (tl("・古い保存データ{0}回", self.stats['stale']) if self.stats["stale"] else "")


NET = Net()


def fetch_cached(url: str, force: bool = False, max_age: float | None = None, loader=None):
    """URLの応答を返す。保存データが新しければ通信せずにそれを使い、古ければ通信して保存し直す。
    max_age(時間)を渡すと、設定の代わりにそれを使う。404 も保存し、同じURLを何度も取りに行かない。
    loader を渡すと、http_json の代わりにそれで取得する(JSONでないページ用。復号はしない)。"""
    net = NET
    if net.cache is None:
        net.stats["net"] += 1
        net.local.info = {"source": "net", "fetched": time.time()}
        return (loader or http_json)(url)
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
        raise ApiError(tl("保存データだけを使う設定です(このURLの保存データがありません)"))
    net.throttle()
    try:
        raw = (loader or http_json)(url)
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
    data = raw if loader else maybe_decode(raw)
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
            raise NotFound(tl("列車 {no} の記録が api.rail.re に見つかりません", no=no))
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
                raise NotFound(tl("車両 {label} の履歴が api.rail.re に見つかりません", label=label))
        if self.records:
            self.records.add_emu(label, rows)
            self._cover(label, rows, self._fetched_at())
            rows = self.records.emu_rows(label)
        return rows

    def _cover(self, label: str, rows: list[dict], ts: float):
        """この取得で「記録が全部そろっている」範囲を覚える。30件で打ち切られた応答は、最初の日が途中かもしれない。"""
        if not rows:
            return
        end = service_day(dt.datetime.fromtimestamp(ts, dt.timezone(dt.timedelta(hours=8)))) - dt.timedelta(days=1)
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
                    role = tl("当駅発着")
                elif fr == self.station:
                    role = tl("当駅始発")
                elif to == self.station:
                    role = tl("当駅終着")
                else:
                    role = tl("途中停車")        # 自駅が始発でも終着でもない = 停車(arr/dep が別の時刻)
            else:
                role = tl("発車")                # 発車表(cn7extdeparture)は出る列車だけ。始発かどうかは不明
            self.items.append({"train": train, "service": it.get("service", ""), "route": it.get("route", ""),
                               "from": fr, "to": to,
                               "dep": dep, "arr": arr, "role": role,
                               "time": arr if role == tl("当駅終着") else dep})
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
        self.known: dict[str, str] = {DEFAULT_KID: tl("深圳")}   # 駅ID -> 駅名
        self.boards: dict[str, dict] = {}                     # 駅ID -> {station, update, enabled, data}
        self._maps: dict[str, Board] = {}
        if path and os.path.exists(path):
            with open(path, encoding="utf-8") as f:
                d = json.load(f)
            self.known.update(d.get("known", {}))
            self.boards = d.get("boards", {})
        self._rebuild()

    @classmethod
    def load(cls, path: str, legacy: str | None = None, seed: str | None = None):
        """発車表を読む。legacy は旧版(departure_board.json)、seed は、別の言語の発車表のファイル。
        まだこの言語の発車表がなければ、seed の駅の一覧(使用ONのもの)を引き継ぎ、seed_kids に入れる(データは、取得し直す)。"""
        bs = cls(path)
        bs.seed_kids = []
        if not bs.boards and legacy and os.path.exists(legacy):      # 旧版の departure_board.json を引き継ぐ
            with open(legacy, encoding="utf-8") as f:
                bs.add_response(DEFAULT_KID, json.load(f))
        elif not bs.boards and seed and os.path.exists(seed):
            try:
                with open(seed, encoding="utf-8") as f:
                    d = json.load(f)
            except (OSError, ValueError):
                d = {}
            for kid, b in (d.get("boards") or {}).items():
                if b.get("enabled", True):
                    bs.seed_kids.append(kid)
                    bs.known.setdefault(kid, b.get("station") or (d.get("known") or {}).get(kid, kid[:8]))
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
            raise ApiError(tl("発車表の形式ではありません"))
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
            data = maybe_decode(f(STATIONROUTE_URL_TEMPLATE.format(kid=kid, loc=data_locale())))
        except ApiError:
            data = maybe_decode(f(DEPARTURE_URL_TEMPLATE.format(kid=kid, loc=data_locale())))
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

    def train_numbers(self) -> set:
        """使用ONの発着表に載っている列車番号すべて。"""
        out = set()
        for kid, b in self.boards.items():
            if b.get("enabled", True) and kid in self._maps:
                out.update(r["train"] for r in self._maps[kid].items if r.get("train"))
        return out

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
            role = tl("始発") if n == origin else tl("終着") if n == dest else ""
            if role == tl("始発"):
                v["arr"] = ""
            if role == tl("終着"):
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
    return tl("確認{m}日: ", m=m) + "、".join(items[:6]) + ("…" if len(items) > 6 else "")


def build_diagram(api: Api, train_no: str, max_days: int = 10, boards: "BoardSet | None" = None, progress=None) -> dict:
    say = progress or (lambda s: None)
    train_no = train_no.strip().upper()
    say(tl("{train_no}  充当履歴を取得中…", train_no=train_no))
    hist = api.train(train_no)
    if not hist:
        raise NotFound(tl("{train_no} の記録が見つかりません", train_no=train_no))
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
        say(tl("{tag}  車両 {emu} の履歴を取得中 ({i}/{0})", len(emus), tag=tag, emu=emu, i=i))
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
            why = tl("車両の記録なし")
        elif iso < min(x["first"] for x in w):
            why = tl("履歴の範囲外(履歴は{0}以降)", min(x['first'] for x in w)[5:])
        elif not any(x["first"] <= iso <= x["end"] for x in w):
            why = tl("本日の記録はまだありません") if day >= today else tl("取得範囲の外(その日の記録は未取得)")
        elif c:
            why = tl("その日の記録に該当列車なし")
        else:
            why = tl("その日の記録なし")
        sdetail.append({"day": day.isoformat(), "emu": r["emu"], "reason": why})
    if not target:
        raise NoVehicleRecord(tl("車両側の履歴に該当日の記録がありません"),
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
    return {"query": train_no, "id": first, "name": diagram_name(first), "legs": legs, "m": len(target),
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
                  "notes": {}, "links": {}, "vehicles": {}, "depots": {}, "rules": {}}
        if path and os.path.exists(path):
            with open(path, encoding="utf-8") as f:
                self.d.update(json.load(f))
        self.d.setdefault("checks", {})
        self.d.setdefault("routes", {})
        self.d.setdefault("poi", {})
        self.d.setdefault("rails", {})
        self.d.setdefault("notes", {})
        self.d.setdefault("links", {})
        self.d.setdefault("vehicles", {})
        self.d.setdefault("depots", {})
        self.d.setdefault("rules", {})
        for emu, w in list(self.d["windows"].items()):          # 旧版: 1つの範囲 → 範囲のリスト
            if isinstance(w, dict):
                self.d["windows"][emu] = [w]
        self._merge_emu_names()
        self._localize_names()

    def _localize_names(self):
        """保存してある運用の表示名(運用の名前・翌日の運用の指定)を、いまの言語にそろえる。別の言語で保存したデータも、そのまま使える。"""
        for did, dg in self.d["diagrams"].items():
            dg["name"] = diagram_name(did)
        for m in self.d["links"].values():
            nx = m.get("next") or ""
            if nx and diagram_id(nx) != nx.strip():
                m["next"] = diagram_name(diagram_id(nx))

    def _merge_emu_names(self):
        """旧表記の車両名(CR400BF-Z-5001)を、そろえた名前(CR400BFZ-5001)に統合する。車両DB・ノート・日別の並び・取得範囲が対象。
        同じ車両が両方の表記にあるときは、新しく更新したほうを優先し、空の項目は古いほうで埋める。"""
        d = self.d
        for old in [e for e in d["vehicles"] if emu_label(e) != e]:
            new, v = emu_label(old), d["vehicles"].pop(old)
            cur = d["vehicles"].get(new)
            if cur:
                older, newer = sorted((v, cur), key=lambda x: x.get("updated", ""))
                v = dict(older)
                v.update({k: x for k, x in newer.items() if x or k not in v})
            if v.get("model") in ("", None, emu_model(old)):
                v["model"] = emu_model(new)
            d["vehicles"][new] = v
        for key in [k for k in d["notes"] if k.startswith("vehicle:") and emu_label(k[8:]) != k[8:]]:
            new = "vehicle:" + emu_label(key[8:])
            val = d["notes"].pop(key)
            d["notes"].setdefault(new, val)
        for old in [e for e in d["windows"] if emu_label(e) != e]:
            wins = d["windows"].pop(old)
            d["windows"].setdefault(emu_label(old), [])
            d["windows"][emu_label(old)] = sorted(d["windows"][emu_label(old)] + wins, key=lambda w: str(w))
        for key in [k for k, c in d["chains"].items() if emu_label(c.get("emu", "")) != c.get("emu", "")]:
            c = d["chains"].pop(key)
            c["emu"] = emu_label(c["emu"])
            d["chains"].setdefault(f"{c['emu']}|{c['day']}", c)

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
            self.d["diagrams"][did] = {"id": did, "name": diagram_name(did), "legs": res["legs"], "m": res["m"],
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

    # ---- 車両データベース(形式・所属・路局・両数・配属日・タグ・備考)
    def get_vehicle(self, emu: str):
        with self.lock:
            return self.d["vehicles"].get(emu_label(emu))

    def set_vehicle(self, emu: str, fields: dict, flush: bool = True) -> str:
        """車両の登録・更新。fields に入れた項目だけを更新する(空文字を入れると、その項目を消す)。"""
        label = emu_label(emu)
        with self.lock:
            cur = dict(self.d["vehicles"].get(label) or {})
            for k in VEHICLE_FIELDS:
                if fields.get(k) is not None:
                    cur[k] = str(fields[k]).strip()
            if not cur.get("model"):
                cur["model"] = emu_model(label)
            cur["updated"] = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
            self.d["vehicles"][label] = cur
            if cur.get("depot"):
                self.d["depots"].setdefault(cur["depot"], {"bureau": cur.get("bureau", ""), "note": ""})
            if flush:
                self.flush()
        return label

    def set_vehicles(self, emus: list[str], fields: dict, flush: bool = True) -> int:
        """まとめて登録。空の項目は、既存の値を消さずに飛ばす。"""
        keep = {k: v for k, v in fields.items() if v not in (None, "")}
        with self.lock:
            for e in emus:
                self.set_vehicle(e, keep, flush=False)
            if flush:
                self.flush()
        return len(emus)

    def delete_vehicle(self, emu: str):
        with self.lock:
            self.d["vehicles"].pop(emu_label(emu), None)
            self.flush()

    def depot_names(self) -> list[str]:
        with self.lock:
            names = set(self.d["depots"]) | {v.get("depot", "") for v in self.d["vehicles"].values()}
            names |= {r.get("depot", "") for r in self.d["rules"].values()}
        return sorted(n for n in names if n)

    def get_rule(self, kind: str, target: str):
        with self.lock:
            return self.d["rules"].get(f"{kind}:{target}")

    def set_rule(self, kind: str, target: str, depot: str, note: str = "", flush: bool = True):
        """「この列車(運用)は原則この所属」という手動の決まり。kind は "train" か "diagram"。所属が空なら消す。"""
        with self.lock:
            key = f"{kind}:{target}"
            if depot.strip():
                self.d["rules"][key] = {"depot": depot.strip(), "note": note.strip(),
                                        "updated": dt.datetime.now().strftime("%Y-%m-%d %H:%M")}
                self.d["depots"].setdefault(depot.strip(), {"bureau": "", "note": ""})
            else:
                self.d["rules"].pop(key, None)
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

    def cache_dict(self, kind: str) -> dict:
        """駅名・路線名を含む保存データ(routes / poi / rails)。言語ごとに別に持つ(日本語は従来の名前のまま、他の言語は routes@enus のように)。"""
        loc = data_locale()
        return self.d.setdefault(kind if loc == "jajp" else f"{kind}@{loc}", {})

    def get_cache(self, kind: str, key: str):
        with self.lock:
            return self.cache_dict(kind).get(key)

    def put_cache(self, kind: str, key: str, val: dict, flush: bool = True):
        with self.lock:
            self.cache_dict(kind)[key] = val
            if flush:
                self.flush()

    def get_route(self, train: str):
        with self.lock:
            return self.cache_dict("routes").get(train.strip().upper())

    def put_route(self, train: str, route: dict, flush: bool = True):
        with self.lock:
            self.cache_dict("routes")[train.strip().upper()] = route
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

    def make_resolver(self):
        """chain -> (運用ID または「始発の列車番号?」, partial) を返す関数を作る。Store.resolve と同じ結果。

        高速化の要点: resolve は、呼ぶたびに全運用の列車集合を作り直し、全運用を走査する。
        ここでは、列車→運用の逆引き索引を一度だけ作り、候補の運用だけを比べる。
        同点のときの順序(運用の保存順)・一致率・partial の判定は resolve と同じ。
        たくさんの chain を照合するとき(翌日の連携・Excel出力・保存済みの運用の表示)に使う。"""
        with self.lock:
            diagrams = list(self.d["diagrams"].items())
            diagram_trains = {did: self._trains(d["legs"]) for did, d in diagrams}
        order = {did: i for i, (did, _) in enumerate(diagrams)}
        train_to_diagrams = defaultdict(list)
        for did, trains in diagram_trains.items():
            for train in trains:
                train_to_diagrams[train].append(did)

        def resolve(chain: dict):
            trains = set(chain["trains"])
            if not trains:
                return "?", False
            candidates = set()
            for train in trains:
                candidates.update(train_to_diagrams.get(train, ()))
            best, best_inter = None, 0
            # len(trains) は一定なので、重なりが大きいほど一致率も大きい
            for did in sorted(candidates, key=order.__getitem__):
                inter = len(trains & diagram_trains[did])
                if inter > best_inter:
                    best, best_inter = did, inter
            if best and best_inter / len(trains) >= 0.5:
                partial = (best_inter / len(diagram_trains[best]) < 0.8 or chain["edge"] or chain["progress"])
                return best, partial
            return chain["trains"][0] + "?", False

        return resolve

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
        return tl("未照合")
    st = ci.get("status")
    if st == "ok":
        k = ci.get("skipped", 0)
        return tl("照合済 {0}日", ci.get('m', '?')) + (tl("(欠{k})", k=k) if k else "")
    return {"novehicle": tl("車両記録なし"), "notrain": tl("列車記録なし")}.get(st, tl("未照合"))


def build_train_list(store: "Store", boards: "BoardSet | None" = None, cache: "Cache | None" = None, scope: str = "diagram") -> list[dict]:
    """列車番号の一覧(C1, C2, … D1, … の順)。scope="diagram" は、保存済みの運用に入っている列車。
    scope="all" は、それに加えて、照合した列車と、発着表に載っている列車も含める。
    各行: train, type, did(運用ID。なければ空), dname, from, dep, to, arr, check(照合の文字), last_date, last_emu。"""
    with store.lock:
        diagrams = list(store.d["diagrams"].items())
        checks = dict(store.d["checks"])
    in_dg = {}
    for did, d in diagrams:                                       # 列車 -> 運用(保存順で、先に入っている運用)
        for l in d["legs"]:
            if l["kind"] != "gap" and l.get("train"):
                in_dg.setdefault(l["train"], did)
    trains = set(in_dg)
    if scope == "all":
        trains |= set(checks)
        if boards:
            trains |= boards.train_numbers()
    latest = cache.train_latest() if cache is not None else {}
    names = {did: d["name"] for did, d in diagrams}
    rows = []
    for t in sorted(trains, key=natural_key):
        info = (boards.lookup(t) if boards else None) or {}
        did = in_dg.get(t, "")
        ld = latest.get(t)
        rows.append({"train": t, "type": train_type(t), "did": did, "dname": names.get(did, ""),
                     "from": info.get("from", ""), "dep": info.get("dep", ""), "to": info.get("to", ""), "arr": info.get("arr", ""),
                     "check": check_text(store.check_info(t)), "last_date": ld[0] if ld else "", "last_emu": ld[1] if ld else ""})
    return rows


def batch_check(api: Api, trains: list[str], store: Store, boards: "BoardSet | None" = None, max_days: int = 10,
                skip_done: bool = True, progress=None, cancel=None, max_workers: int | None = None) -> dict:
    """列車をスレッドプールで並行照合する。

    API取得・運用組み立ては並行して行う。組み立てた運用は、各作業が Store のロックの下で保存する
    (「似た運用を探して合算」を一続きで行うため。こうすると、あとから始まる同じ運用の列車を飛ばせる)。
    JSONファイルへの書き出し(flush)は、この関数のメイン処理側だけで行うので、ファイルへの同時書き込みはない。
    - 通信の間隔(settings の interval)は、並行していても全体で守られる。
    - 同じ運用の別の列車が、先に保存されていれば、その列車は飛ばす(同じ運用を何度も組み立てない)。
    - 通信エラーが3回続いたら、残りを取り消して中断する(結果は保存してから、ApiError を投げる)。
    - max_workers を省略すると、設定(batch_workers、既定 4)を使う。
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

    if max_workers is None:
        max_workers = NET.settings.d.get("batch_workers", 4)
    workers = max(1, min(int(max_workers), len(todo)))
    finished = [0]
    stop = threading.Event()              # 中断・取り消しが決まったら、まだ始めていない列車は始めない

    def counters() -> str:
        return (tl("完了 {0}/{1}・保存 {2}・飛ばし {3}・記録なし {4}・エラー {5}・{6}", finished[0], len(todo), stats['saved'], stats['skipped'], stats['novehicle'] + stats['notrain'], stats['error'], NET.text()))

    def build_one(item):
        i, train = item
        if stop.is_set() or (cancel and cancel()):
            return i, train, None, None
        if skip_done and store.is_checked(train):          # 先に保存された同じ運用の列車
            return i, train, "skip", None
        # 各作業は自分の Api を持つ。渡された取得関数(fetch)と、保存データ・メモリのキャッシュは引き継ぐ。
        task_api = Api(fetch=api.fetch, delay=api.delay, ttl=api.ttl, records=api.records)
        task_api.cache, task_api._force, task_api._forced = api.cache, api._force, api._forced
        try:
            def prog(msg, i=i):
                say(tl("一括照合 {i}/{0}  {msg}   [{1}]", len(todo), counters(), i=i, msg=msg))
            result = build_diagram(task_api, train, max_days, boards, progress=prog)
            with store.lock:                      # 似た運用を探して合算するまでを、一続きで行う
                store.save(result, store.find_similar(result), flush=False)
            return i, train, "saved", None
        except Exception as exc:
            return i, train, None, exc

    futures = {}
    errors_in_row, abort = 0, None
    with ThreadPoolExecutor(max_workers=workers, thread_name_prefix="emu-check") as pool:
        for item in enumerate(todo, 1):
            if cancel and cancel():
                stats["stopped"] = True
                break
            futures[pool.submit(build_one, item)] = item

        for future in as_completed(futures):
            if cancel and cancel():
                stats["stopped"] = True
                stop.set()
                for pending in futures:
                    pending.cancel()
            try:
                i, train, result, exc = future.result()
            except Exception as unexpected:
                stats["error"] += 1
                say(tl("一括照合: 内部エラー {unexpected}", unexpected=unexpected))
                continue

            if result is None and exc is None:
                stats["stopped"] = True
                continue
            finished[0] += 1
            if result == "skip":
                stats["skipped"] += 1
                errors_in_row = 0
            elif result == "saved":
                stats["saved"] += 1
                errors_in_row = 0
                if stats["saved"] % 10 == 0:
                    store.flush()
            elif isinstance(exc, (NoVehicleRecord, NotFound)):
                store.record_failure(train, exc, flush=False)
                stats["novehicle" if isinstance(exc, NoVehicleRecord) else "notrain"] += 1
                errors_in_row = 0
            elif exc is not None:
                stats["error"] += 1
                say(tl("一括照合 {train}: {exc}", train=train, exc=exc))
                errors_in_row += 1 if isinstance(exc, ApiError) else 0
                if errors_in_row >= 3:                         # 通信が続けて失敗したら、残りを取り消して中断
                    abort = exc
                    stop.set()
                    for pending in futures:
                        pending.cancel()
                    break

            say(tl("一括照合 完了 {0}/{1}  [{2}]", finished[0], len(todo), counters()))

    store.flush()
    if abort:
        raise abort
    return stats


def diagram_ends(legs: list[dict]) -> tuple[str, str]:
    """運用の出庫駅(最初の列車の発駅)と入庫駅(最後の列車の着駅)。駅が分かっているときだけ。"""
    real = [l for l in legs if l["kind"] != "gap"]
    return (real[0].get("from", ""), real[-1].get("to", "")) if real else ("", "")


def next_day_stats(store: "Store") -> dict:
    """運用ごとに、同じ車両が翌日どの運用に入ったかの実績。

    高速化: 運用との照合は Store.make_resolver の索引で行い、同じ列車の並びの結果は使い回す。
    (edge/progress は partial にしか効かず、この集計は運用名だけを使うので、並びが同じなら結果も同じ)
    """
    with store.lock:
        chains = list(store.d["chains"].values())
        wins = {e: [(dt.date.fromisoformat(w["first"]), dt.date.fromisoformat(w["end"])) for w in wl]
                for e, wl in store.d["windows"].items()}
    resolve_indexed = store.make_resolver()
    by = defaultdict(dict)
    for c in chains:
        by[c["emu"]][dt.date.fromisoformat(c["day"])] = c
    stats = defaultdict(Counter)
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
                b = tl("記録なし")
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
            nxt, src = lk["next"], tl("手動")
        elif st:
            top = next((x for x in st["next"] if x[0] != tl("記録なし")), None)
            nxt, src = (top[0], tl("実績 {0}/{1}", top[1], st['total'])) if top else (tl("記録なし"), tl("実績 {0}/{0}", st['total']))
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
        nxt = diagram_id(m.get("next") or "")
        if not pr or not pr.get("emu") or nxt not in ids:
            continue
        if nxt in out:
            out[nxt]["conflict"] = True
            out[nxt]["from"] += tl("・{a}", a=a)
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
        s["role"] = tl("始発") if i == 0 else tl("終着") if i == n - 1 else ""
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
    url = ROUTE_URL_TEMPLATE.format(route=urllib.parse.quote(key, safe=""), loc=data_locale())
    data = maybe_decode((fetch or (lambda u: fetch_cached(u, force=force)))(url))
    if not isinstance(data, dict) or not data.get("sections"):
        raise NotFound(tl("列車 {train} の停車駅データがありません", train=train))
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
    data = maybe_decode((fetch or fetch_cached)(SEARCH_URL_TEMPLATE.format(kw=urllib.parse.quote(keyword.strip())) + ("" if data_locale() == "jajp" else "&locale=" + data_locale())))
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
    data = maybe_decode((fetch or (lambda u: fetch_cached(u, force=force)))(POI_URL_TEMPLATE.format(kid=kid, loc=data_locale())))
    if not isinstance(data, dict):
        raise NotFound(tl("駅 {0} の情報がありません", kid[:8]))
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
    data = maybe_decode((fetch or (lambda u: fetch_cached(u, force=force)))(FEATURE_URL_TEMPLATE.format(eid=eid, loc=data_locale())))
    r = parse_line(data)
    if not r["stations"]:
        raise NotFound(tl("路線 {0} の駅一覧がありません", eid[:8]))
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
            say(tl("{0} の路線を調べています…", stops[i]['name']))
            try:
                for ln in get_station_lines(kid, store, fetch)["lines"]:
                    if ln["eid"]:
                        cand[ln["eid"]] = ln["name"]
            except ApiError:
                continue
        best = None
        for eid, name in cand.items():
            if eid not in tried:
                say(tl("路線 {name} の駅を調べています…", name=name))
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
            per[t] = {"emu": recs[t]["emu"], "kind": tl("確定"), "src": t, "time": recs[t]["date"].strftime("%H:%M")}
        elif src:
            before = [x for x in src if order.index(x) < i]
            pick = before[-1] if before else [x for x in src if order.index(x) > i][0]
            per[t] = {"emu": recs[pick]["emu"], "kind": tl("推定"), "src": pick, "time": recs[pick]["date"].strftime("%H:%M"),
                      "agree": votes[recs[pick]["emu"]], "conflict": len(votes) > 1}
        else:
            per[t] = {"emu": None, "kind": tl("不明")}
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
    if p["kind"] == tl("確定"):
        return tl("{0} (確定 {1})", p['emu'], p['time'])
    if p["kind"] == tl("推定"):
        return tl("{0} (推定: {1} {2}より", p['emu'], p['src'], p['time']) + (tl("・競合あり") if p.get("conflict") else "") + ")"
    return tl("不明(本日の記録なし)")


def vehicle_history(api: Api, emu: str, store: "Store | None" = None) -> dict:
    """車両1両の日別の運用。保存済みの運用に当てはまればその名前、なければ「始発の列車番号?」。
    これまでに取得してためた記録をすべて使う。記録のない日は、取得範囲の内なら「記録なし」、外なら「未取得」。"""
    emu = emu_label(emu)
    today = china_today()
    hist = api.emu(emu)
    cov = (api.coverage(emu) if hasattr(api, "coverage") else None) or None
    chains = chains_from_history(hist, today, cov)
    if not chains:
        raise NotFound(tl("車両 {emu} の記録がありません", emu=emu))
    first, last = min(chains), max(max(chains), today - dt.timedelta(days=1))
    covered = (lambda d: any(a <= d <= b for a, b in cov)) if cov else (lambda d: True)
    rows, day = [], last
    while day >= first:
        c = chains.get(day)
        if c is None:
            lab = tl("記録なし") if covered(day) else tl("未取得")
            rows.append({"day": day.isoformat(), "emu": emu, "label": lab, "state": lab if lab == tl("記録なし") else tl("取得範囲の外"),
                         "trains": [], "first": "", "last": "", "known": False})
        else:
            label, partial = store.resolve(c) if store else (c["trains"][0] + "?", False)
            state = (tl("取得範囲の端") if c["edge"] else tl("進行中") if c["progress"] else tl("一部のみ") if partial else "")
            rows.append({"day": c["day"], "emu": emu, "label": label, "state": state, "trains": c["trains"],
                         "first": hhmm(c["mins"][0]), "last": hhmm(c["mins"][-1]), "known": not label.endswith("?")})
        day -= dt.timedelta(days=1)
    wins = ([{"first": a.isoformat(), "end": b.isoformat()} for a, b in cov] if cov else
            [{"first": first.isoformat(), "end": last.isoformat()}])
    return {"emu": emu, "rows": rows,
            "chains": {f"{emu}|{c['day']}": c for c in chains.values()}, "windows": {emu: wins}}


# ----------------------------------------------------------------- 車両データベース・所属(原則)
VEHICLE_FIELDS = ("model", "depot", "bureau", "cars", "since", "tags", "note")
CSV_COLUMNS = [(tl("車両"), None), (tl("形式"), "model"), (tl("所属"), "depot"), (tl("路局"), "bureau"), (tl("両数"), "cars"),
               (tl("配属日"), "since"), (tl("タグ"), "tags"), (tl("備考"), "note")]
CSV_EXTRA = [tl("運用実績(日)"), tl("最終記録日"), tl("よく入る運用")]          # 書き出しだけ(読み込みでは無視)


def emu_model(label: str) -> str:
    """CR400BFBS-5348 -> CR400BFBS(車両番号の前の部分)。"""
    m = re.match(r"^(.*?)-?\d+$", (label or "").strip().upper())
    return m.group(1).rstrip("-") if m else ""


def parse_emu_list(text: str) -> list[str]:
    """貼り付けた文字から車両を取り出す(空白・改行・カンマ・読点で区切る)。番号のないものは捨てる。"""
    out = []
    for tok in re.split(r"[\s,、;；，→]+", text or ""):
        tok = tok.strip().strip("。.")
        if re.search(r"[A-Za-z]", tok) and re.search(r"\d{3,5}$", tok):
            label = emu_label(tok)
            if label not in out:
                out.append(label)
    return out


def diagram_label(label: str) -> str:
    """日別の並びの照合結果を、表示用の名前にする。保存済みの運用は「G3運用」、未保存は「C8021?」のまま。"""
    return label if label.endswith("?") else diagram_name(label)


def known_vehicles(store: "Store", cache: "Cache | None" = None) -> list[str]:
    """登録した車両と、記録に出てきた車両(日別の並び・保存データ)をまとめた一覧。"""
    with store.lock:
        s = set(store.d["vehicles"]) | {c["emu"] for c in store.d["chains"].values()}
    if cache is not None:
        s |= set(cache.emus())
    return sorted(s)


def vehicle_usage(store: "Store") -> dict:
    """車両ごとの運用の実績。{車両: {"days", "last", "diagrams": Counter(運用名または「始発?」→日数)}}"""
    resolver = store.make_resolver()
    with store.lock:
        chains = list(store.d["chains"].values())
    use = defaultdict(lambda: {"days": 0, "last": "", "diagrams": Counter()})
    for c in chains:
        u = use[c["emu"]]
        u["days"] += 1
        u["last"] = max(u["last"], c["day"])
        u["diagrams"][resolver(c)[0]] += 1
    return use


class DepotIndex:
    """車両の所属(車両DB)と、実際の充当から、列車・運用が原則どの所属の車両で走るかを判定する。
    例: G3 と G10 に充当された車両が、ほとんど「上海虹橋動車所」なら、原則 上海虹橋動車所の運用。
    手動のルール(set_rule)があれば、それが先。実績での判定は、所属が分かる充当が depot_min 件以上で、
    いちばん多い所属が depot_share 以上のときだけ。"""

    def __init__(self, store: "Store", cache: "Cache | None" = None, share: float | None = None, min_n: int | None = None):
        s = NET.settings.d
        self.share = float(s.get("depot_share", 0.6) if share is None else share)
        self.min_n = int(s.get("depot_min", 3) if min_n is None else min_n)
        with store.lock:
            self.vehicles = {e: v.get("depot", "") for e, v in store.d["vehicles"].items()}
            self.rules = dict(store.d["rules"])
            chains = list(store.d["chains"].values())
            self.dg_trains = {did: [l["train"] for l in d["legs"] if l["kind"] != "gap"] for did, d in store.d["diagrams"].items()}
        resolver = store.make_resolver()
        self.dg_depots, self.dg_emus, self.dg_unknown = defaultdict(Counter), defaultdict(Counter), Counter()
        for c in chains:
            label = resolver(c)[0]
            if label.endswith("?"):
                continue
            self.dg_emus[label][c["emu"]] += 1
            dep = self.vehicles.get(c["emu"], "")
            if dep:
                self.dg_depots[label][dep] += 1
            else:
                self.dg_unknown[label] += 1
        self.tr_depots, self.tr_unknown = defaultdict(Counter), Counter()
        if cache is not None:
            for train, emu, n in cache.train_emu_counts():
                dep = self.vehicles.get(emu, "")
                if dep:
                    self.tr_depots[train][dep] += n
                else:
                    self.tr_unknown[train] += n

    def _judge(self, counts: Counter, unknown: int, rule: dict | None) -> dict:
        known = sum(counts.values())
        top = counts.most_common(1)[0] if counts else None
        j = {"depot": "", "source": "", "share": "", "known": known, "unknown": unknown,
             "counts": counts.most_common(), "note": ""}
        if rule:
            j.update(depot=rule["depot"], source=tl("規則"), note=rule.get("note", ""),
                     share=tl("実績 {0}/{known}", counts.get(rule['depot'], 0), known=known) if known else "")
        elif top and known >= self.min_n and top[1] / known >= self.share:
            j.update(depot=top[0], source=tl("実績"), share=f"{top[1]}/{known}")
        return j

    def train(self, train: str) -> dict:
        train = train.strip().upper()
        return self._judge(Counter(self.tr_depots.get(train, {})), self.tr_unknown.get(train, 0), self.rules.get(f"train:{train}"))

    def diagram(self, did: str) -> dict:
        counts, unknown = Counter(self.dg_depots.get(did, {})), self.dg_unknown.get(did, 0)
        if sum(counts.values()) < self.min_n:                 # 運用の日別の記録が少ないときは、列車ごとの充当も足す
            for t in self.dg_trains.get(did, []):
                counts.update(self.tr_depots.get(t, {}))
                unknown += self.tr_unknown.get(t, 0)
        return self._judge(counts, unknown, self.rules.get(f"diagram:{did}"))

    def for_train(self, train: str, did: str | None = None) -> dict:
        """列車の所属(原則)。優先順: 列車の規則 → 運用の規則 → 列車の実績 → 運用の実績。"""
        jt = self.train(train)
        jd = self.diagram(did) if did else None
        if jt["source"] == tl("規則"):
            return jt
        if jd and jd["source"] == tl("規則"):
            return jd
        if jt["depot"]:
            return jt
        return jd if jd and jd["depot"] else jt

    def vehicle_depot(self, emu: str) -> str:
        return self.vehicles.get(emu_label(emu), "")


def depot_text(j: dict | None, counts: bool = False) -> str:
    """判定結果を、表示用の文字にする。例: 上海虹橋動車所(実績 11/12) / 上海虹橋動車所(規則)"""
    if not j:
        return ""
    if j["depot"]:
        return f"{j['depot']}({tl('規則') if j['source'] == tl('規則') else tl('実績')}" + (f" {j['share']}" if j["share"] else "") + ")"
    if counts and j["counts"]:
        return tl("未判定(") + tl("・").join(f"{d} {n}" for d, n in j["counts"][:3]) + ")"
    return ""


def candidate_vehicles(index: "DepotIndex", did: str, exclude=(), limit: int = 5) -> list[tuple]:
    """今日まだ記録のない運用に入りそうな車両。その運用に入った実績の多い順で、所属が違う車両と、今日ほかの運用に
    入っている車両は外す。所属が分かっているのに実績の少ない所属の車両も、最後に足す。[(車両, 実績の日数), ...]"""
    depot = index.diagram(did)["depot"]
    out = [(e, n) for e, n in index.dg_emus.get(did, Counter()).most_common()
           if e not in exclude and (not depot or index.vehicles.get(e, "") in (depot, ""))]
    if depot and len(out) < limit:
        have = {e for e, _ in out}
        out += [(e, 0) for e, dep in sorted(index.vehicles.items()) if dep == depot and e not in have and e not in exclude]
    return out[:limit]


def vehicles_csv(store: "Store", cache: "Cache | None" = None) -> str:
    """車両データベースをCSV(文字列)にする。登録していない車両も、記録に出てきたものは載せる。"""
    use = vehicle_usage(store)
    out = io.StringIO()
    w = csv.writer(out)
    w.writerow([c for c, _ in CSV_COLUMNS] + CSV_EXTRA)
    for emu in known_vehicles(store, cache):
        v, u = store.get_vehicle(emu) or {}, use.get(emu)
        top = u["diagrams"].most_common(1)[0] if u and u["diagrams"] else None
        w.writerow([emu, v.get("model") or emu_model(emu)] + [v.get(f, "") for _, f in CSV_COLUMNS[2:]]
                   + [u["days"] if u else 0, u["last"] if u else "", tl("{0} {1}日", diagram_label(top[0]), top[1]) if top else ""])
    return out.getvalue()


def import_vehicles_csv(store: "Store", text: str) -> dict:
    """CSVから車両データベースに読み込む。空のセルは、既存の値を消さない。1行目が「車両」なら見出しとして読む。"""
    rows = list(csv.reader(io.StringIO((text or "").lstrip("\ufeff"))))
    if not rows:
        return {"new": 0, "updated": 0, "skipped": 0}
    head = [c.strip() for c in rows[0]]
    if head and head[0] == tl("車両"):
        cols = {i: dict(CSV_COLUMNS).get(n) for i, n in enumerate(head)}
        data = rows[1:]
    else:
        cols = {i: f for i, (_, f) in enumerate(CSV_COLUMNS)}
        data = rows
    new = upd = skipped = 0
    for row in data:
        if not row or not row[0].strip():
            continue
        if not (re.search(r"[A-Za-z]", row[0]) and re.search(r"\d{3,5}$", row[0].strip())):
            skipped += 1
            continue
        label = emu_label(row[0])
        fields = {cols[i]: c.strip() for i, c in enumerate(row) if i > 0 and cols.get(i) and c.strip()}
        existed = store.get_vehicle(label) is not None
        store.set_vehicle(label, fields, flush=False)
        new, upd = new + (not existed), upd + bool(existed)
    store.flush()
    return {"new": new, "updated": upd, "skipped": skipped}


# ----------------------------------------------------------------- 車両データベースのサイトからの自動取得
PASSEARCH_URL = "https://emu.passearch.info/index.php"
PASSEARCH_KINDS = {"model": tl("車型"), "bureau": tl("路局"), "department": tl("動車所"), "number": tl("車組号")}     # サイトの type= の値


def _html_rows(html: str) -> list[list[dict]]:
    """HTMLの表を、行ごとのセル({text, hrefs})にする。</td> や </tr> が省かれていても、タグの大文字小文字が違っても読めるよう、
    タグの対応は見ずに、<tr> と <td>/<th> の位置で区切る。"""
    html = re.sub(r"(?is)<(script|style)\b.*?</\1\s*>", " ", html or "")
    rows = []
    for chunk in re.split(r"(?i)<tr\b[^>]*>", html)[1:]:
        chunk = re.split(r"(?i)</tr\s*>|</table\s*>", chunk, 1)[0]
        cells = []
        for c in re.split(r"(?i)<t[dh]\b[^>]*>", chunk)[1:]:
            hrefs = [_html.unescape(h) for h in re.findall(r"""(?is)<a\b[^>]*?\bhref\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+))""", c) for h in h if h]
            text = _html.unescape(re.sub(r"(?s)<[^>]*>", " ", c)).replace("\xa0", " ")
            cells.append({"text": re.sub(r"\s+", " ", text).strip(), "hrefs": hrefs})
        if cells:
            rows.append(cells)
    return rows


def _rows_from_links(html: str) -> list[dict]:
    """表として読めないときの第2の方法。車両ごとの「詳細」リンク(emu_detail.php?keyword=…)を目印に、
    その手前の、車型・路局・動車所のリンク(index.php?type=…&keyword=…)と文字から、1両分を読む。"""
    html = re.sub(r"(?is)<(script|style)\b.*?</\1\s*>", " ", html or "")
    anchors = []
    for m in re.finditer(r"(?is)<a\b([^>]*)>(.*?)</a\s*>", html):
        h = re.search(r"""(?is)\bhref\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+))""", m.group(1))
        href = _html.unescape(next((g for g in h.groups() if g is not None), "")) if h else ""
        q = urllib.parse.parse_qs(urllib.parse.urlparse(href).query)
        anchors.append({"s": m.start(), "e": m.end(), "href": href, "type": (q.get("type") or [""])[0], "kw": (q.get("keyword") or [""])[0]})
    rows, prev = [], 0
    for a in anchors:
        if "emu_detail" not in a["href"] or not (re.search(r"[A-Za-z]", a["kw"]) and re.search(r"\d{3,5}$", a["kw"])):
            continue
        mine = [x for x in anchors if prev <= x["s"] and x["e"] <= a["s"]]
        last = lambda t: next((x for x in reversed(mine) if x["type"] == t), None)
        bur, dep, mod = last("bureau"), last("department"), last("model")
        tail_from = max([x["e"] for x in (dep, bur) if x] or [prev])
        tokens = [re.sub(r"\s+", " ", _html.unescape(t)).strip() for t in re.split(r"<[^>]*>", html[tail_from:a["s"]])]
        tokens = [t for t in tokens if t]
        label = emu_label(a["kw"])
        note = tokens[1] if len(tokens) > 1 else ""
        m = re.search(r"(\d+)\s*[编編]\s*[组組]", note)
        rows.append({"emu": label, "model": mod["kw"] if mod else emu_model(label), "bureau": bur["kw"] if bur else "",
                     "depot": dep["kw"] if dep else "", "maker": tokens[0] if tokens else "", "note": note, "cars": m.group(1) if m else ""})
        prev = a["e"]
    return rows


def parse_passearch(html: str) -> dict:
    """車両データベースのサイトの1ページを読む。
    rows = [{emu, model, bureau, depot, maker, note, cars}]、total = 該当件数、pages = 全ページ数(分からなければ None)。
    車両の名前は、「詳細」のリンクの keyword(例: CR200JC-0501)を使う。ない行は 車型-車組号 で作る。"""
    rows = []
    for cells in _html_rows(html):
        if len(cells) < 6:
            continue
        model, no, bureau, depot, maker, note = (c["text"] for c in cells[:6])
        label = ""
        for c in cells:
            for h in c["hrefs"]:
                kw = urllib.parse.parse_qs(urllib.parse.urlparse(h).query).get("keyword", [""])[0]
                if "emu_detail" in h and kw and re.search(r"[A-Za-z]", kw) and re.search(r"\d{3,5}$", kw):
                    label = emu_label(kw)
        if not label and re.search(r"[A-Za-z]", model) and re.fullmatch(r"\d{3,5}", no):
            label = emu_label(f"{model}-{no}")
        if not label:
            continue                                                  # 見出し行・空の行
        m = re.search(r"(\d+)\s*[编編]\s*[组組]", note)
        rows.append({"emu": label, "model": model, "bureau": bureau, "depot": depot, "maker": maker, "note": note,
                     "cars": m.group(1) if m else ""})
    if not rows:
        rows = _rows_from_links(html)
    text = _html.unescape(re.sub(r"(?s)<[^>]*>", " ", html or ""))
    t = re.search(r"共有符合条件的记录\s*(\d+)\s*条", text)
    g = re.search(r"[(（]\s*(\d+)\s*/\s*(\d+)\s*[)）]", text)
    return {"rows": rows, "total": int(t.group(1)) if t else None, "pages": int(g.group(2)) if g else None}


def passearch_url(kind: str, keyword: str, page: int = 1) -> str:
    return PASSEARCH_URL + "?" + urllib.parse.urlencode({"type": kind, "keyword": keyword, "pagenum": page})


def _passearch_diag(html, url: str) -> str:
    """表を読み取れなかったときの説明。応答の先頭を見せ、保存データのフォルダに応答のHTMLを残す(あとで形を確かめられるように)。"""
    html = html if isinstance(html, str) else ""
    saved = ""
    if NET.cache is not None and NET.cache.path != ":memory:":
        try:
            path = os.path.join(os.path.dirname(os.path.abspath(NET.cache.path)), "passearch_last.html")
            with open(path, "w", encoding="utf-8") as f:
                f.write(f"<!-- {url} -->\n" + html)
            saved = tl("\n応答のHTMLを {path} に保存しました。", path=path)
        except OSError:
            pass
    head = re.sub(r"\s+", " ", _html.unescape(re.sub(r"(?s)<[^>]*>", " ", re.sub(r"(?is)<(script|style)\b.*?</\1\s*>", " ", html)))).strip()[:200]
    return (tl("サイトの表を読み取れませんでした。応答の先頭: {0}", head or tl('(空)')) + saved)


def fetch_passearch(kind: str, keyword: str, force: bool = False, progress=None, cancel=None, max_pages: int = 300) -> list[dict]:
    """サイトの検索結果を、全ページ分たどって集める。取得したページは保存データに残る(取得間隔は設定の「車両データベースのサイト」)。"""
    if kind not in PASSEARCH_KINDS:
        raise ApiError(tl("検索の種類が違います: {kind}", kind=kind))
    keyword = (keyword or "").strip()
    if not keyword:
        raise ApiError(tl("キーワードを入れてください"))
    want = None
    if kind == "number":
        # サイトの「車組号」検索は番号だけ(形式をまたいで同じ番号が出る)。CRH1A-1001 のように車両名で入れたときは、その1両に絞る
        if re.search(r"[A-Za-z]", keyword):
            want = emu_label(keyword)
            keyword = (re.search(r"(\d{3,5})$", want) or [None, ""])[1]
        if not re.fullmatch(r"\d{1,5}", keyword):
            raise ApiError(tl("車組号は、番号(例: 1001)か車両名(例: CRH1A-1001)で入れてください"))
    out, seen, pages, page = [], set(), 1, 1
    while page <= min(pages, max_pages):
        if cancel and cancel():
            break
        url = passearch_url(kind, keyword, page)
        html = fetch_cached(url, force=force, loader=http_text)
        r = parse_passearch(html if isinstance(html, str) else "")
        if not r["rows"] and not force and r["total"] != 0:        # 読めなかったページは、保存データを使わずに1回取り直す
            html = fetch_cached(url, force=True, loader=http_text)
            r = parse_passearch(html if isinstance(html, str) else "")
        if page == 1:
            pages = r["pages"] or 1
            if not r["rows"]:
                if r["total"] == 0:
                    raise NotFound(tl("該当する車両がありません: {0} {keyword}", PASSEARCH_KINDS[kind], keyword=keyword))
                raise ApiError(_passearch_diag(html, url))
        for row in r["rows"]:
            if row["emu"] not in seen:
                seen.add(row["emu"])
                out.append(row)
        if progress:
            progress(tl("車両DBのサイトから取得中 {page}/{pages}ページ({0}両)", len(out), page=page, pages=pages))
        page += 1
    if not out and not (cancel and cancel()):
        raise NotFound(tl("該当する車両がありません: {0} {keyword}", PASSEARCH_KINDS[kind], keyword=keyword))
    if want:
        out = [r for r in out if r["emu"] == want]
        if not out:
            raise NotFound(tl("該当する車両がありません: {want}(サイトでは、車型の名前が違う場合があります)", want=want))
    return out


def import_passearch(store: "Store", rows: list[dict], overwrite: bool = False) -> dict:
    """サイトから取った車両を、車両DBに入れる。路局・所属・両数は、既存が空のときだけ入れる(overwrite なら、サイトの値で置き換える)。
    備考は、既存が空のときだけ入れる(自分で書いた備考を消さない)。サイトの値が空の項目は、既存の値を消さない。"""
    new = upd = same = 0
    for r in rows:
        label = emu_label(r["emu"])
        cur = store.get_vehicle(label)
        fields = {}
        for k in ("bureau", "depot", "cars"):
            if r.get(k) and (overwrite or not (cur or {}).get(k)) and (cur or {}).get(k) != r[k]:
                fields[k] = r[k]
        if r.get("note") and not (cur or {}).get("note"):
            fields["note"] = r["note"]
        if cur is not None and not fields:
            same += 1
            continue
        store.set_vehicle(label, fields, flush=False)
        new, upd = new + (cur is None), upd + (cur is not None)
    store.flush()
    return {"new": new, "updated": upd, "unchanged": same, "total": len(rows)}


# ----------------------------------------------------------------- Excel出力
def export_excel(store: Store, path: str, boards: "BoardSet | None" = None, days: int | None = None,
                 cache: "Cache | None" = None):
    """Excelに出力する。本体は emu_excel.py(画面からは、別のプロセスで動かして、出力中も操作できるようにしている)。
    これは、コマンドラインやテスト用の、同期して動く版。"""
    import emu_excel
    return emu_excel.export_excel(store, path, boards, days, cache)


# ----------------------------------------------------------------- コマンドライン
def print_result(res: dict):
    print(tl("{0}  ({1}日分 / 検索: {2})", res['name'], res['m'], res['query']))
    for i, lg in enumerate(res["legs"], 1):
        mark = {"gap": tl(" (欠落?)"), "est": tl(" (推定)"), "ok": ""}[lg["kind"]]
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
    ap.add_argument("--vehicles-export", help="車両データベースをCSVに書き出す")
    ap.add_argument("--vehicles-import", help="CSVから車両データベースに読み込む")
    ap.add_argument("--vehicles-site", metavar="キーワード", help="車両データベースのサイト(emu.passearch.info)から取得して車両DBに読み込む(例: CR200J)")
    ap.add_argument("--site-type", choices=list(PASSEARCH_KINDS), default="model", help="--vehicles-site の検索の種類(model=車型 bureau=路局 department=動車所 number=車組号)")
    ap.add_argument("--overwrite", action="store_true", help="--vehicles-site で、既存の路局・所属・両数をサイトの値で置き換える")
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
    if a.vehicles_site:
        got = fetch_passearch(a.site_type, a.vehicles_site, progress=print)
        print("車両DBに読み込み:", import_passearch(store, got, overwrite=a.overwrite))
    if a.vehicles_import:
        with open(a.vehicles_import, encoding="utf-8-sig") as f:
            print("車両DBに読み込み:", import_vehicles_csv(store, f.read()))
    if a.vehicles_export:
        with open(a.vehicles_export, "w", encoding="utf-8-sig", newline="") as f:
            f.write(vehicles_csv(store, NET.cache))
        print("車両DBを書き出し:", a.vehicles_export)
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
