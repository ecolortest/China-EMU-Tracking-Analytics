"""Excel出力。画面(emu_gui.py)からは、別のプロセスで動かす(出力中も、画面を操作できるようにするため)。

- export_excel(store, path, boards, days, cache) … Excelを作る本体(同期。コマンドライン・テスト用)。emu_core.export_excel も、これを呼ぶ。
- ExcelJob … 画面から使う。運用データ・発車表・設定の写しを一時フォルダに書き、`python emu_excel.py …` を子プロセスで起動する。
  poll() で終わったか確かめ、cancel() で中止できる。出力は一時ファイルに作り、完了してから置き換える(中止・失敗で、既存のファイルを壊さない)。
- 子プロセスの入口は main()。標準出力に `EXCEL-OK <path>`、失敗したら標準エラーに `EXCEL-ERROR <種類>\t<メッセージ>` を出して、終了コード 1。
  言語は、環境変数 EMU_LANG で引き継ぐ(i18n.py が起動時に読む)。
"""
from __future__ import annotations

import argparse
import copy
import datetime as dt
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
from collections import Counter

import emu_core as core
from emu_core import (CSV_COLUMNS, CSV_EXTRA, NET, DepotIndex, Store, depot_text, diagram_label, emu_model, fill_stations,
                      known_vehicles, natural_key, next_day_map, vehicle_usage, weekday_name)
from i18n import tl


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
    dindex = DepotIndex(store, cache)         # 運用の所属(原則)を判定する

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
        raise ValueError(tl("保存済みの運用がありません"))
    filled = {}
    for d in diagrams:                        # 最新の発着表で駅を埋め、欠落(?)を判定し直す
        legs = copy.deepcopy(d["legs"])
        filled[d["id"]] = fill_stations(legs, boards) if boards else legs
    NB = max(len(v) for v in filled.values())
    nd = next_day_map(store, boards)

    # --- 車両×日 の表を先に作る(運用表の出現数が参照する)
    cells, vehicles, dmin, dmax = {}, set(), None, None
    resolver = store.make_resolver()
    for key, ch in store.d["chains"].items():
        label, partial = resolver(ch)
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
    ws.title = tl("運用表")
    ws.cell(1, 1, tl("運用"))
    for k in range(NB):
        for j, t in enumerate([tl("駅"), tl("発時刻"), tl("列車番号"), tl("到着時刻")]):
            ws.cell(1, 2 + 4 * k + j, t)
    cfin = 2 + 4 * NB
    ws.cell(1, cfin, tl("駅"))
    for j, t in enumerate([tl("確認本数"), tl("推定"), tl("欠落?"), tl("表内出現数"), tl("出庫駅"), tl("入庫駅"), tl("翌日の運用"), tl("所属(原則)"), tl("ノート"), tl("参考")]):
        ws.cell(1, cfin + 1 + j, t)
    for c in range(1, cfin + 11):
        x = ws.cell(1, c)
        x.font, x.fill, x.alignment, x.border = font(True), hdr, center, line
    first_t, last_t = L(4), L(4 + 4 * (NB - 1))
    vlast_col = L(1 + max(len(dates), 1))
    vsheet, est, gap_txt, none_txt = tl("車両運用"), tl("推定"), tl("(欠落?)"), tl("記録なし")      # シート名と、数式が探す文字(セルに出す文字と同じもの)
    vrange = f"'{vsheet}'!$B$2:${vlast_col}${max(len(vlist), 1) + 1}"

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
                    gap_txt if lg["kind"] == "gap" else (lg["train"] + (f" ({est})" if lg["kind"] == "est" else "")),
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
        row_id = d["id"]
        rng = f"${first_t}{r}:${last_t}{r}"
        mod = f"--(MOD(COLUMN({rng})-COLUMN(${first_t}{r}),4)=0)"
        ws.cell(r, cfin + 1, f'=SUMPRODUCT({mod},--({rng}<>""),--(LEFT({rng},1)<>"("),--ISERROR(SEARCH("{est}",{rng})))')
        ws.cell(r, cfin + 2, f'=SUMPRODUCT({mod},--ISNUMBER(SEARCH("{est}",{rng})))')
        ws.cell(r, cfin + 3, f'=SUMPRODUCT({mod},--({rng}="{gap_txt}"))')
        ws.cell(r, cfin + 4, f'=COUNTIF({vrange},"{row_id}*")')
        for j in range(1, 5):
            ws.cell(r, cfin + j).font, ws.cell(r, cfin + j).alignment = font(), center
        info = nd.get(d["id"], {})
        nt = store.get_note("diagram", d["id"])
        vals = [info.get("start", ""), info.get("stable", ""),
                (info.get("next", "") + (f" ({info['source']})" if info.get("source") else "")),
                depot_text(dindex.diagram(d["id"])),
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
    for j, w in enumerate([10, 10, 22, 26, 40, 90]):
        ws.column_dimensions[L(cfin + 5 + j)].width = w
    ws.cell(1, cfin + 4).comment = Comment(tl("車両運用シートの表内で、この運用名(「運用」を除く)で始まるセルの数。"), "emu_core")

    # --- 車両運用
    wv = wb.create_sheet(vsheet)
    wv.cell(1, 1, tl("車両"))
    for j, d in enumerate(dates):
        wv.cell(1, 2 + j, f"{d.month}/{d.day:02d}({weekday_name(d)})")
    wv.cell(1, 2 + len(dates), tl("所属"))                     # 日付の列のあとに、車両DBの所属を出す(日付の列の位置は変えない)
    for c in range(1, 3 + max(len(dates), 1)):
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
                v = tl("記録なし")
            x = wv.cell(r, 2 + j, v)
            x.font, x.alignment = font(color=BLUE), center
        dep = wv.cell(r, 2 + len(dates), (store.get_vehicle(emu) or {}).get("depot", ""))
        dep.font, dep.alignment = font(color=BLUE), left
    wv.column_dimensions[L(2 + len(dates))].width = 20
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
        wv.conditional_formatting.add(area, FormulaRule(formula=[f'B2="{none_txt}"'], fill=PatternFill("solid", bgColor="F2F2F2", fgColor="F2F2F2"), font=Font(name=FN, color="808080")))
        notes = [tl("* = 車両履歴の一部だけ(欠落・途中・取得範囲の端)　? = まだ保存していない運用(始発として記録された列車の番号)"),
                 tl("記録なし = 取得した期間内に記録がない日　空欄 = 取得範囲の外"),
                 tl("色は多く出た運用の上位6つ")]
        for i, t in enumerate(notes):
            c = wv.cell(len(vlist) + 3 + i, 1, t)
            c.font = font(italic=True, color="595959")

    # --- 凡例
    wl = wb.create_sheet(tl("凡例・出典"))
    wl.column_dimensions["A"].width = 22
    wl.column_dimensions["B"].width = 110
    rows = [(tl("中国EMU 運用表の凡例"), None), ("", None),
            (tl("運用表"), tl("1行が1運用。「駅・発時刻・列車番号・到着時刻」の4列が1本分。青い文字は入力、黒い文字は数式。")),
            (tl("車両運用"), tl("1行が1車両、1列が1日。セルにはその日の運用名(始発列車の番号)。")),
            (tl("(欠落?)"), tl("前の列車の着駅と、次の列車の発駅が違う箇所(間を走る列車が記録にありません)。駅が発着表で分かる列車どうしで判定します。")),
            (tl("○○ (推定)"), tl("複数日調べて1日しか出なかった列車。入るかどうかは未確定です。")),
            (tl("駅"), tl("その列車を出る駅。直前の列車の着駅にもなります(欠落の列の駅は、前の列車の着駅)。")),
            (tl("到着時刻"), tl("api.rail.re の記録時刻(終点の到着時刻とほぼ一致)。")),
            (tl("発時刻・行先"), tl("発車表にある列車だけ記入。発車表は更新時期が古い場合があります。")),
            (tl("所属(原則)"), tl("運用に実際に充当された車両の所属(車両DB)から判定した、原則どの動車所の車両で走る運用か。手動のルールがあればそれ。")),
            (tl("車両運用の所属"), tl("各車両の所属(車両DBに登録した値)。日付の列のあとに出ます。")),
            (tl("出庫駅・入庫駅"), tl("運用の最初の列車の発駅・最後の列車の着駅(「入庫駅」は、ノート・連携で決めた入庫駅があればそれ)。")),
            (tl("翌日の運用"), tl("手動で決めた連携、なければ、同じ車両が翌日に入った運用の実績(多いもの)。カッコ内は、手動か、実績の回数です。")),
            (tl("車両運用の期間"), tl("最新の日から{days}日分(設定で変更。0 = 記録のあるすべての日)。保存データにためた古い記録も取り込みます。", days=days) if days else tl("記録のあるすべての日。保存データにためた古い記録も取り込みます。")),
            (tl("出典"), tl("api.rail.re/train/・/emu/(各車両は直近30件だけ返りますが、取り直すたびにためています)。出力日: ") + dt.date.today().isoformat())]
    for i, (a, b) in enumerate(rows, 1):
        x = wl.cell(i, 1, a)
        x.font = font(bold=(i == 1))
        if b:
            y = wl.cell(i, 2, b)
            y.font, y.alignment = font(), Alignment(wrap_text=True, vertical="top")
    # --- 車両DB(登録した車両と、記録に出てきた車両)
    allv = known_vehicles(store, cache)
    if allv:
        wd = wb.create_sheet(tl("車両DB"))
        use = vehicle_usage(store)
        for j, t in enumerate([c for c, _ in CSV_COLUMNS] + CSV_EXTRA):
            x = wd.cell(1, 1 + j, t)
            x.font, x.fill, x.alignment, x.border = font(True), hdr, center, line
        for i, emu in enumerate(allv, 2):
            v, u = store.get_vehicle(emu) or {}, use.get(emu)
            top = u["diagrams"].most_common(1)[0] if u and u["diagrams"] else None
            vals = [emu, v.get("model") or emu_model(emu)] + [v.get(f, "") for _, f in CSV_COLUMNS[2:]] + [
                u["days"] if u else 0, u["last"] if u else "", tl("{0} {1}日", diagram_label(top[0]), top[1]) if top else ""]
            for j, val in enumerate(vals):
                c = wd.cell(i, 1 + j, val)
                c.font, c.alignment = font(color=BLUE if j < len(CSV_COLUMNS) else "000000"), left
        for col, w in zip("ABCDEFGHIJK", (18, 14, 20, 10, 8, 12, 14, 30, 12, 12, 18)):
            wd.column_dimensions[col].width = w
        wd.freeze_panes = "B2"
    # --- ノート(運用・列車・車両)
    if store.d["notes"]:
        wn = wb.create_sheet(tl("ノート"))
        for j, t in enumerate([tl("種類"), tl("対象"), tl("ノート"), tl("更新")]):
            x = wn.cell(1, 1 + j, t)
            x.font, x.fill, x.alignment, x.border = font(True), hdr, center, line
        kinds = {"diagram": tl("運用"), "train": tl("列車"), "vehicle": tl("車両")}
        for i, (key, rec) in enumerate(sorted(store.d["notes"].items(), key=lambda kv: natural_key(kv[0])), 2):
            kind, _, ident = key.partition(":")
            for j, v in enumerate([kinds.get(kind, kind), ident, rec["text"], rec.get("updated", "")]):
                c = wn.cell(i, 1 + j, v)
                c.font, c.alignment = font(color=BLUE), Alignment(wrap_text=True, vertical="top")
        for col, w in zip("ABCD", (8, 18, 100, 16)):
            wn.column_dimensions[col].width = w
        wn.freeze_panes = "A2"
    wb.save(path)



# ----------------------------------------------------------------- 別プロセスで動かす
SNAPSHOT_FILES = ("store.json", "boards.json", "settings.json")       # 一時フォルダに書く、運用データ・発車表・設定の写し


def write_snapshot(folder: str, store: Store, boards, settings: dict) -> None:
    """画面が持っている最新のデータを、一時フォルダに書く(子プロセスが読む。保存ファイルを直接読ませない: 書き込み中に読まないため)。"""
    with store.lock:
        with open(os.path.join(folder, "store.json"), "w", encoding="utf-8") as f:
            json.dump(store.d, f, ensure_ascii=False)
    if boards is not None:
        with open(os.path.join(folder, "boards.json"), "w", encoding="utf-8") as f:
            json.dump({"known": boards.known, "boards": boards.boards}, f, ensure_ascii=False)
    with open(os.path.join(folder, "settings.json"), "w", encoding="utf-8") as f:
        json.dump(settings, f, ensure_ascii=False)


def run_snapshot(folder: str, out: str, cache_path: str | None = None, days: int | None = None) -> None:
    """写しを読んで、Excelを out に出力する(子プロセスの本体)。一時ファイルに作ってから置き換える。"""
    store = Store(os.path.join(folder, "store.json"))
    bpath = os.path.join(folder, "boards.json")
    boards = core.BoardSet(bpath) if os.path.exists(bpath) else None
    with open(os.path.join(folder, "settings.json"), encoding="utf-8") as f:
        NET.settings.d.update(json.load(f))
    cache = core.Cache(cache_path, readonly=True) if cache_path else None
    part = out + ".part"
    try:
        delay = float(os.environ.get("EMU_EXCEL_TEST_DELAY", "0") or 0)          # テスト用: 時間のかかる出力のまねをする
        if delay:
            time.sleep(delay)
        export_excel(store, part, boards, days=days, cache=cache)
        os.replace(part, out)
    finally:
        if cache is not None:
            cache.db.close()
        if os.path.exists(part):
            os.remove(part)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Excel出力(別プロセス用)")
    ap.add_argument("--dir", required=True, help="運用データ・発車表・設定の写しのフォルダ")
    ap.add_argument("--out", required=True)
    ap.add_argument("--cache", default=None, help="保存データ(SQLite)")
    ap.add_argument("--days", type=int, default=None)
    a = ap.parse_args(argv)
    for stream in (sys.stdout, sys.stderr):                 # Windows(日本語)は、パイプへの出力が cp932 になるので、親が読めるように UTF-8 にそろえる
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass
    try:
        run_snapshot(a.dir, a.out, a.cache, a.days)
    except ImportError:
        print("EXCEL-ERROR openpyxl\topenpyxl", file=sys.stderr)
        return 1
    except PermissionError as e:
        print(f"EXCEL-ERROR locked\t{e}", file=sys.stderr)
        return 1
    except Exception as e:  # noqa: BLE001
        print("EXCEL-ERROR error\t" + " ".join(str(e).split()), file=sys.stderr)
        return 1
    print("EXCEL-OK")
    return 0


def _decode(b) -> str:
    """子プロセスの出力を、文字にする。UTF-8のはずだが、違っていても(Windowsの cp932 など)、落とさない。"""
    if not b:
        return ""
    if isinstance(b, str):
        return b
    import locale
    for enc in ("utf-8", locale.getpreferredencoding(False), "cp932"):
        try:
            return b.decode(enc)
        except (UnicodeDecodeError, LookupError):
            continue
    return b.decode("utf-8", "replace")


class ExcelJob:
    """画面から使う、Excel出力の子プロセス。起動したらすぐ戻る(画面は止まらない)。
    poll() … 実行中は None。終わったら (成功か, 種類, 文字) を1回返す(種類: ok / openpyxl / locked / error / cancelled)。cancel() … 中止。"""

    def __init__(self, store: Store, boards, out: str, cache_path: str | None = None, days: int | None = None):
        self.out, self.started, self._result, self._cancelled = out, time.time(), None, False
        self.folder = tempfile.mkdtemp(prefix="emu_excel_")
        try:
            write_snapshot(self.folder, store, boards, dict(NET.settings.d))
            cmd = [sys.executable, os.path.abspath(__file__), "--dir", self.folder, "--out", out]
            if cache_path:
                cmd += ["--cache", cache_path]
            if days is not None:
                cmd += ["--days", str(days)]
            import i18n
            env = dict(os.environ, EMU_LANG=i18n.LANG, PYTHONDONTWRITEBYTECODE="1", PYTHONIOENCODING="utf-8", PYTHONUTF8="1")
            flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0
            self.proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, env=env, creationflags=flags)
        except Exception:
            shutil.rmtree(self.folder, ignore_errors=True)
            raise

    @property
    def seconds(self) -> int:
        return int(time.time() - self.started)

    def poll(self):
        if self._result is not None:
            return None
        code = self.proc.poll()
        if code is None:
            return None
        out, err = (_decode(b) for b in self.proc.communicate())
        if self._cancelled:
            self._result = (False, "cancelled", "")
        elif code == 0 and "EXCEL-OK" in out:
            self._result = (True, "ok", self.out)
        else:
            line = next((l for l in err.splitlines() if l.startswith("EXCEL-ERROR ")), "")
            kind, _, msg = line[len("EXCEL-ERROR "):].partition("\t")
            self._result = (False, kind or "error", msg or (err.strip().splitlines() or [tl("Excel出力に失敗しました")])[-1])
        self._cleanup()
        return self._result

    def cancel(self) -> None:
        self._cancelled = True
        if self.proc.poll() is None:
            self.proc.terminate()
            try:
                self.proc.wait(timeout=5)
            except subprocess.TimeoutExpired:
                self.proc.kill()
        if os.path.exists(self.out + ".part"):
            try:
                os.remove(self.out + ".part")
            except OSError:
                pass

    def _cleanup(self) -> None:
        shutil.rmtree(self.folder, ignore_errors=True)


if __name__ == "__main__":
    sys.exit(main())
