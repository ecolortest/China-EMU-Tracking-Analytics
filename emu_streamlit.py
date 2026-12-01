"""emu_streamlit.py ― 列車番号から運用を検索・保存・Excel出力する Streamlit Web GUI
起動: streamlit run emu_streamlit.py   (Excel出力には pip install openpyxl が必要)
"""
import copy
import os
import tempfile
import threading
import time
import pandas as pd
import streamlit as st

import emu_core as core
import emu_excel
import i18n
from i18n import tl

APP_DIR = os.path.dirname(os.path.abspath(__file__))


def _get_writable_dir() -> str:
    # Prefer APP_DIR if writable (e.g. local run); otherwise use /tmp on Streamlit Cloud
    probe = os.path.join(APP_DIR, ".write_test")
    try:
        with open(probe, "w") as f:
            f.write("ok")
        os.remove(probe)
        return APP_DIR
    except OSError:
        data_dir = os.path.join(tempfile.gettempdir(), "china_emu_data")
        os.makedirs(data_dir, exist_ok=True)
        # Copy seed JSON files from APP_DIR if present and not yet in data_dir
        for fname in os.listdir(APP_DIR):
            if fname.endswith(".json"):
                dst = os.path.join(data_dir, fname)
                if not os.path.exists(dst):
                    try:
                        with open(os.path.join(APP_DIR, fname), "rb") as sf, open(dst, "wb") as df:
                            df.write(sf.read())
                    except OSError:
                        pass
        return data_dir


DATA_DIR = _get_writable_dir()
STORE_PATH = os.path.join(DATA_DIR, "emu_data.json")
BOARDS_PATH = os.path.join(
    DATA_DIR,
    "boards.json" if i18n.data_locale() == "jajp" else f"boards_{i18n.data_locale()[:2]}.json",
)
SEED_BOARDS_PATH = os.path.join(APP_DIR, "boards.json") if i18n.data_locale() != "jajp" else None
LEGACY_BOARD_PATH = os.path.join(DATA_DIR, "departure_board.json")
CACHE_PATH = os.path.join(DATA_DIR, "http_cache.sqlite")
SETTINGS_PATH = os.path.join(DATA_DIR, "settings.json")

DEPOT_ALL, DEPOT_NONE = tl("すべて"), tl("(所属不明)")
TL_DG, TL_ALL = tl("運用に入っている列車"), tl("すべて(照合済み・発車表を含む)")


@st.cache_resource
def get_backend():
    import sqlite3

    store = core.Store(STORE_PATH)
    boards = core.BoardSet.load(
        BOARDS_PATH,
        LEGACY_BOARD_PATH if i18n.data_locale() == "jajp" else None,
        SEED_BOARDS_PATH,
    )
    try:
        core.NET.configure(CACHE_PATH, SETTINGS_PATH)
    except sqlite3.OperationalError:
        # Fallback to in-memory SQLite if disk SQLite cannot be opened/written
        core.NET.configure(":memory:", SETTINGS_PATH)

    # Ensure thread-safe SQLite connection across Streamlit script reruns/threads
    if core.NET.cache is not None and getattr(core.NET.cache, "db", None) is not None:
        db_path = getattr(core.NET.cache, "path", CACHE_PATH)
        try:
            core.NET.cache.db.close()
            conn = sqlite3.connect(db_path, check_same_thread=False, timeout=30.0)
            conn.execute("PRAGMA journal_mode=WAL;")
            conn.execute("PRAGMA busy_timeout=30000;")
            core.NET.cache.db = conn
        except sqlite3.OperationalError:
            conn = sqlite3.connect(":memory:", check_same_thread=False)
            core.NET.cache.db = conn

    api = core.Api(records=core.NET.cache)
    return store, boards, api


def init_state():
    defaults = {
        "train_no": "",
        "days": 10,
        "offline": True,
        "result": None,
        "saved_view": None,
        "summary_text": "",
        "status_msg": "",
        "veh": None,
        "emu_query": "",
        "cur_train": "",
        "today_cache": {},
        "lines_text": {},
        "dfilter": DEPOT_ALL,
        "dinclude": True,
        "note_kind": "diagram",
        "note_ident": "",
        "vdb_sel": "",
        "line_dialog_lines": [],
        "line_dialog_stations": [],
        "line_dialog_eid": "",
        "line_dialog_rail": "",
        "station_search_res": [],
        "pending_confirm": None,
        "pending_search": None,
        "excel_bytes": None,
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


def show_diagram_result(res):
    st.session_state.result = res
    st.session_state.saved_view = None
    gaps = sum(1 for l in res["legs"] if l["kind"] == "gap")
    ests = sum(1 for l in res["legs"] if l["kind"] == "est")
    sk = tl(" / 使えなかった日 {0}(車両履歴の範囲外など)", len(res["skipped"])) if res["skipped"] else ""
    st.session_state.summary_text = tl(
        "{0}  ―  {1}本 / {2}日分  (推定 {ests}・欠落? {gaps}){sk}",
        res["name"],
        len(res["legs"]) - gaps,
        res["m"],
        ests=ests,
        gaps=gaps,
        sk=sk,
    )
    st.session_state.status_msg = tl("検索しました。内容を確認して「この運用を保存」を押してください。")


def show_saved_diagram(d, msg):
    st.session_state.result = None
    st.session_state.saved_view = d
    n = sum(1 for l in d["legs"] if l["kind"] != "gap")
    st.session_state.summary_text = tl(
        "{0}  ―  {n}本 / {1}日分  (保存: {2})",
        d["name"],
        d.get("m", "?"),
        d.get("updated", ""),
        n=n,
    )
    st.session_state.status_msg = msg


def run_search(api, store, boards, force=False):
    no = st.session_state.train_no.strip().upper()
    if not no:
        return
    st.session_state.train_no = no

    if st.session_state.offline and not force:
        d = store.find_by_train(no)
        if d:
            show_saved_diagram(
                d, tl("保存済みから表示しました(最新を取得するには「保存済みを優先」を外して検索)")
            )
            return

    ci = store.check_info(no)
    if not force and ci and ci.get("status") in ("novehicle", "notrain"):
        detail = "\n".join((ci.get("detail") or [])[:5])
        st.session_state.pending_confirm = {
            "type": "research_train",
            "no": no,
            "msg": tl(
                "{no} は {0} に照合済みで、結果は「{1}」でした。\n{detail}\n\nもう一度取得しますか?",
                ci.get("at", ""),
                core.check_text(ci),
                no=no,
                detail=detail,
            ),
        }
        return

    days = max(1, min(30, int(st.session_state.days or 10)))
    try:
        with st.spinner(tl("取得中…")):
            res = core.build_diagram(api, no, days, boards)
        show_diagram_result(res)
    except Exception as exc:  # noqa: BLE001
        st.session_state.status_msg = tl("エラー")
        if isinstance(exc, (core.NoVehicleRecord, core.NotFound)) and store.record_failure(no, exc):
            detail = "\n".join((getattr(exc, "detail", None) or [str(exc)])[:5])
            st.warning(
                tl(
                    "{no}: {0}\n{detail}\n\n発車表の「照合」列に記録しました。",
                    core.check_text(store.check_info(no)),
                    no=no,
                    detail=detail,
                )
            )
        else:
            st.error(str(exc))


def sync_dfilter(widget_key: str):
    st.session_state.dfilter = st.session_state[widget_key]


def depot_pass(principal: str, others: list) -> bool:
    f = (st.session_state.dfilter or "").strip()
    if f in ("", DEPOT_ALL):
        return True
    if f == DEPOT_NONE:
        return not principal
    names = [principal] + (list(others) if st.session_state.dinclude else [])
    return any(f.casefold() in n.casefold() for n in names if n)


def depot_ok(did, idx) -> bool:
    j = idx.diagram(did) if idx else None
    return depot_pass(j["depot"] if j else "", [d for d, _ in j["counts"]] if j else [])


def fetch_boards_sync(boards, kids, force=False):
    ok, ng = [], []
    prog = st.progress(0.0, text=tl("発車表を取得中…"))
    for i, kid in enumerate(kids, 1):
        prog.progress(
            i / max(1, len(kids)),
            text=tl("発車表を取得中… {i}/{0}  {1}", len(kids), boards.known.get(kid, kid[:8]), i=i),
        )
        try:
            boards.fetch(kid, force=force)
            ok.append(kid)
        except core.ApiError as e:
            ng.append(f"{boards.known.get(kid, kid[:8])}: {e}")
        time.sleep(0.3)
    prog.empty()
    st.session_state.status_msg = tl(
        "発車表を{0}駅取得しました。次の検索・表示から駅名と発時刻に反映されます。", len(ok)
    )
    if ng:
        st.warning(tl("取得できなかった駅:\n") + "\n".join(ng))


def main():
    st.set_page_config(page_title=tl("中国EMU 運用検索"), layout="wide")
    store, boards, api = get_backend()
    init_state()

    has_depot = bool(store.d["vehicles"] or store.d["rules"])
    dindex = core.DepotIndex(store, core.NET.cache) if has_depot else None

    # Apply any queued search triggered by widgets lower down on the previous run
    if st.session_state.pending_search:
        ps = st.session_state.pending_search
        st.session_state.pending_search = None
        st.session_state.train_no = ps["train_no"]
        if "offline" in ps:
            st.session_state.offline = ps["offline"]
        run_search(api, store, boards, force=ps.get("force", False))

    # --- Top Search & Global Controls ---
    c1, c2, c3, c4, c5, c6 = st.columns([2, 1, 1.3, 1.8, 1.6, 1.5])
    with c1:
        st.text_input(tl("列車番号"), key="train_no", placeholder="G1 / D1 / C1")
    with c2:
        st.number_input(tl("調べる日数"), min_value=1, max_value=30, step=1, key="days")
    with c3:
        st.write("")
        st.write("")
        st.checkbox(tl("保存済みを優先"), key="offline")
    with c4:
        st.write("")
        st.write("")
        if st.button(tl("検索"), type="primary", use_container_width=True, key="w_auto_9"):
            run_search(api, store, boards)
    with c5:
        lang_names = list(i18n.LANGS.values())
        cur_lang_name = i18n.LANGS[i18n.LANG]
        sel_lang = st.selectbox(tl("言語"), lang_names, index=lang_names.index(cur_lang_name), key="w_auto_10")
        if sel_lang != cur_lang_name:
            code = next((k for k, v in i18n.LANGS.items() if v == sel_lang), i18n.LANG)
            core.NET.settings.d["lang"] = code
            core.NET.settings.save()
            store.flush()
            if core.NET.cache is not None:
                core.NET.cache.db.commit()
            st.info(tl("表示言語を {0} に変えました。アプリを再起動して反映してください。", i18n.LANGS[code]))
    with c6:
        st.write("")
        st.write("")
        if st.button(tl("発車表を更新"), use_container_width=True, key="w_auto_11"):
            fetch_boards_sync(boards, list(boards.boards) or [core.DEFAULT_KID], force=True)
            st.rerun()

    # Confirmation Banner (replaces modal askyesno)
    if st.session_state.pending_confirm:
        pc = st.session_state.pending_confirm
        with st.warning(pc["msg"]):
            b_yes, b_no = st.columns([1, 5])
            if b_yes.button(tl("はい"), key="confirm_yes"):
                st.session_state.pending_confirm = None
                if pc["type"] == "research_train":
                    st.session_state.pending_search = {"train_no": pc["no"], "force": True}
                    st.rerun()
            if b_no.button(tl("いいえ"), key="confirm_no"):
                st.session_state.pending_confirm = None
                st.rerun()

    # Seed boards prompt on first run in non-Japanese locale
    if getattr(boards, "seed_kids", None):
        kids = list(boards.seed_kids)
        with st.info(
            tl("この言語の駅名の発車表がまだありません。これまで使っていた {0} 駅ぶんを取得しますか?(通信します)", len(kids))
        ):
            s1, s2 = st.columns([1, 5])
            if s1.button(tl("取得する"), key="seed_yes"):
                boards.seed_kids = []
                fetch_boards_sync(boards, kids)
                st.rerun()
            if s2.button(tl("スキップ"), key="seed_no"):
                boards.seed_kids = []
                st.rerun()

    if st.session_state.summary_text:
        st.subheader(st.session_state.summary_text)

    # Global Save / Excel / Settings Bar
    g1, g2, g3, g4 = st.columns([1.6, 1.6, 1.8, 4])
    with g1:
        if st.button(
            tl("この運用を保存"),
            disabled=(st.session_state.result is None),
            use_container_width=True,
         key="w_auto_12"):
            res = st.session_state.result
            sim = store.find_similar(res)
            if sim:
                st.session_state["save_sim_id"] = sim
            else:
                did = store.save(res, None)
                st.session_state.status_msg = tl(
                    "保存しました: {name}  (保存済み {0}件)",
                    len(store.d["diagrams"]),
                    name=core.diagram_name(did),
                )
                st.rerun()

    if st.session_state.get("save_sim_id"):
        sim = st.session_state["save_sim_id"]
        with st.info(
            tl(
                "よく似た運用『{name}』が保存済みです。上書き更新しますか？別の運用として保存しますか？",
                name=core.diagram_name(sim),
            )
        ):
            sc1, sc2, sc3 = st.columns(3)
            if sc1.button(tl("上書き更新する"), key="w_auto_30"):
                did = store.save(st.session_state.result, sim)
                del st.session_state["save_sim_id"]
                st.session_state.status_msg = tl("保存しました: {name}", name=core.diagram_name(did))
                st.rerun()
            if sc2.button(tl("別の運用として保存する"), key="w_auto_31"):
                did = store.save(st.session_state.result, None)
                del st.session_state["save_sim_id"]
                st.session_state.status_msg = tl("保存しました: {name}", name=core.diagram_name(did))
                st.rerun()
            if sc3.button(tl("キャンセル"), key="w_auto_32"):
                del st.session_state["save_sim_id"]
                st.rerun()

    with g2:
        if st.button(tl("Excelに出力…"), use_container_width=True, key="w_auto_13"):
            if not store.d["diagrams"]:
                st.warning(tl("保存済みの運用がありません。先に検索して保存してください。"))
            else:
                cache = core.NET.cache
                cache_path = cache.path if cache is not None and cache.path != ":memory:" else None
                if cache is not None:
                    cache.db.commit()
                tmp_fd, tmp_path = tempfile.mkstemp(suffix=".xlsx")
                os.close(tmp_fd)
                with st.spinner(tl("Excelに出力中…")):
                    job = emu_excel.ExcelJob(store, boards, tmp_path, cache_path)
                    while True:
                        res = job.poll()
                        if res is not None:
                            break
                        time.sleep(0.2)
                ok, kind, msg = res
                if ok:
                    with open(tmp_path, "rb") as f:
                        st.session_state.excel_bytes = f.read()
                    os.remove(tmp_path)
                    st.session_state.status_msg = tl("Excelの準備ができました。下のボタンからダウンロードしてください。")
                else:
                    if os.path.exists(tmp_path):
                        os.remove(tmp_path)
                    if kind == "openpyxl":
                        st.error(tl("openpyxl が必要です。pip install openpyxl を実行してください。"))
                    else:
                        st.error(msg)

        if st.session_state.excel_bytes:
            st.download_button(
                tl("ダウンロード (china_emu_diagrams.xlsx)"),
                data=st.session_state.excel_bytes,
                file_name="china_emu_diagrams.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
             key="w_auto_33")

    with g3:
        with st.popover(tl("取得間隔・保存データ…"), use_container_width=True):
            render_settings_popover(store)

    with g4:
        st.caption(f"{st.session_state.status_msg}  |  {core.NET.text()}")

    # Build shared depot filter options
    with store.lock:
        all_dids = list(store.d["diagrams"])
    js = [dindex.diagram(did) for did in all_dids] if dindex else []
    depot_names = {j["depot"] for j in js if j["depot"]} | {d for j in js for d, _ in j["counts"]}
    depot_options = (
        [DEPOT_ALL] + sorted(depot_names) + ([DEPOT_NONE] if any(not j["depot"] for j in js) and depot_names else [])
    )

    # --- Main 10 Tabs ---
    tabs = st.tabs(
        [
            tl("運用一覧"),
            tl("充当車両(日別)"),
            tl("車両履歴"),
            tl("保存済み"),
            tl("列車一覧"),
            tl("発車表"),
            tl("本日の充当"),
            tl("ノート・連携"),
            tl("車両DB"),
            tl("駅の設定"),
        ]
    )

    # ============================================================ TAB 1: 運用一覧
    with tabs[0]:
        active = st.session_state.result or st.session_state.saved_view
        if active:
            legs = (
                active["legs"]
                if st.session_state.result
                else core.fill_stations(copy.deepcopy(active["legs"]), boards)
            )
            m = active.get("m", 0)
            rows = []
            i = 0
            for lg in legs:
                if lg["kind"] == "gap":
                    rows.append(
                        {
                            tl("順"): "",
                            tl("列車番号"): tl("(欠落?)"),
                            tl("発駅"): lg.get("from", ""),
                            tl("発時刻"): "",
                            tl("着駅"): lg.get("to", ""),
                            tl("到着(記録)"): "",
                            tl("確認"): "",
                            tl("状態"): tl("前の列車の着駅と次の列車の発駅が違います"),
                        }
                    )
                    continue
                i += 1
                state = tl("推定(1日だけ)") if lg["kind"] == "est" else ""
                if lg.get("arr") and lg["arr"] != lg["rec"]:
                    state = (state + " " if state else "") + tl("時刻表の着 {0}", lg["arr"])
                rows.append(
                    {
                        tl("順"): str(i),
                        tl("列車番号"): lg["train"],
                        tl("発駅"): lg.get("from", ""),
                        tl("発時刻"): lg.get("dep", ""),
                        tl("着駅"): lg.get("to", ""),
                        tl("到着(記録)"): lg["rec"],
                        tl("確認"): f"{lg['n']}/{m}",
                        tl("状態"): state,
                    }
                )
            st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

            leg_trains = [lg["train"] for lg in legs if lg["kind"] != "gap"]
            if leg_trains:
                lc1, lc2 = st.columns([2, 4])
                sel_leg_tr = lc1.selectbox(tl("停車駅・詳細を見る列車"), leg_trains, key="leg_tr_pick")
                if lc2.button(tl("この列車の停車駅・詳細を表示"), key="w_auto_62"):
                    st.session_state.cur_train = sel_leg_tr
                    st.info(tl("「発車表」タブの下部で {0} の詳細を確認できます。", sel_leg_tr))
        else:
            st.info(tl("列車番号を検索するか、「保存済み」タブから運用を開いてください。"))

    # ============================================================ TAB 2: 充当車両(日別)
    with tabs[1]:
        rows2 = []
        if st.session_state.result:
            res = st.session_state.result
            for d in sorted(res["days"], key=lambda x: x["day"], reverse=True):
                memo = tl("・").join(
                    x for x, f in [(tl("取得範囲の端"), d["edge"]), (tl("進行中"), d["progress"])] if f
                )
                if d["match"] < 0.8 and not memo:
                    memo = tl("一部のみ記録")
                rows2.append(
                    {
                        tl("運用日"): d["day"],
                        tl("車両"): d["emu"],
                        tl("一致"): f"{int(d['match'] * 100)}%",
                        tl("備考"): memo,
                        tl("本数"): len(d["trains"]),
                        tl("その日の列車"): " → ".join(d["trains"]),
                    }
                )
            for sd in res.get("skipped_detail", []):
                rows2.append(
                    {
                        tl("運用日"): sd["day"],
                        tl("車両"): sd["emu"],
                        tl("一致"): "",
                        tl("備考"): sd["reason"],
                        tl("本数"): 0,
                        tl("その日の列車"): tl("(この日は使えませんでした)"),
                    }
                )
        elif st.session_state.saved_view:
            d = st.session_state.saved_view
            resolver = store.make_resolver()
            with store.lock:
                for _, ch in sorted(store.d["chains"].items(), key=lambda kv: kv[1]["day"], reverse=True):
                    label, partial = resolver(ch)
                    if label == d["id"]:
                        rows2.append(
                            {
                                tl("運用日"): ch["day"],
                                tl("車両"): ch["emu"],
                                tl("一致"): "",
                                tl("備考"): tl("一部のみ") if partial else "",
                                tl("本数"): len(ch["trains"]),
                                tl("その日の列車"): " → ".join(ch["trains"]),
                            }
                        )
        if rows2:
            st.dataframe(pd.DataFrame(rows2), use_container_width=True, hide_index=True)
            emus_in_days = sorted({r[tl("車両")] for r in rows2 if r[tl("車両")]})
            if emus_in_days:
                dc1, dc2 = st.columns([2, 4])
                pick_emu = dc1.selectbox(tl("車両履歴を調べる車両"), emus_in_days, key="day_emu_pick")
                if dc2.button(tl("車両履歴を取得"), key="w_auto_63"):
                    st.session_state.emu_query = pick_emu
                    try:
                        with st.spinner(tl("{emu} の履歴を取得中…", emu=pick_emu)):
                            st.session_state.veh = core.vehicle_history(api, pick_emu, store)
                        st.rerun()
                    except Exception as exc:  # noqa: BLE001
                        st.error(str(exc))
        else:
            st.info(tl("日別の充当データがありません。"))

    # ============================================================ TAB 3: 車両履歴
    with tabs[2]:
        vc1, vc2, vc3, vc4, vc5 = st.columns([2, 1.3, 1.8, 1.2, 1.2])
        with vc1:
            st.text_input(tl("車両"), key="emu_query", placeholder="CRH1A-1015")
        with vc2:
            st.write("")
            st.write("")
            if st.button(tl("履歴を取得"), type="primary", use_container_width=True, key="w_auto_34"):
                emu = core.emu_label(st.session_state.emu_query)
                if emu:
                    st.session_state.emu_query = emu
                    try:
                        with st.spinner(tl("{emu} の履歴を取得中…", emu=emu)):
                            st.session_state.veh = core.vehicle_history(api, emu, store)
                        st.rerun()
                    except Exception as exc:  # noqa: BLE001
                        st.error(str(exc))
        with vc3:
            st.write("")
            st.write("")
            if st.button(
                tl("この車両の記録を保存"),
                disabled=(st.session_state.veh is None),
                use_container_width=True,
             key="w_auto_35"):
                v = st.session_state.veh
                store.add_chains(v["chains"], v["windows"])
                st.success(
                    tl("{0} の{1}日分の記録を保存しました(Excelの車両運用に出ます)。", v["emu"], len(v["chains"]))
                )
        with vc4:
            st.write("")
            st.write("")
            if st.button(tl("ノートへ"), use_container_width=True, key="w_auto_36"):
                st.session_state.note_kind = "vehicle"
                st.session_state.note_ident = core.emu_label(st.session_state.emu_query)
                st.info(tl("「ノート・連携」タブで編集できます。"))
        with vc5:
            st.write("")
            st.write("")
            if st.button(tl("車両DBへ"), use_container_width=True, key="w_auto_37"):
                st.session_state.vdb_sel = core.emu_label(st.session_state.emu_query)
                st.info(tl("「車両DB」タブで編集できます。"))

        v = st.session_state.veh
        if v:
            used = sum(1 for r in v["rows"] if r["trains"])
            vn = store.get_note("vehicle", v["emu"])
            vdb = store.get_vehicle(v["emu"]) or {}
            vinfo = (
                " / ".join(
                    x
                    for x in (
                        tl("形式 {0}", vdb["model"]) if vdb.get("model") else "",
                        tl("所属 {0}", vdb["depot"]) if vdb.get("depot") else "",
                    )
                    if x
                )
                if vdb
                else ""
            )
            st.markdown(
                f"**{v['emu']}** ― {used}{tl('日分の運用')} {vinfo} "
                + (f"| {tl('ノート')}: {vn['text'][:60]}" if vn else "")
            )
            vrows = [
                {
                    tl("運用日"): r["day"],
                    tl("運用"): r["label"],
                    tl("状態"): r["state"],
                    tl("本数"): len(r["trains"]),
                    tl("最初"): r["first"],
                    tl("最後"): r["last"],
                    tl("列車の並び"): " → ".join(r["trains"]),
                }
                for r in v["rows"]
            ]
            st.dataframe(pd.DataFrame(vrows), use_container_width=True, hide_index=True)

            day_choices = [r["day"] for r in v["rows"] if r["trains"]]
            if day_choices:
                vd1, vd2 = st.columns([2, 4])
                sel_vday = vd1.selectbox(tl("運用を表示・検索する日"), day_choices, key="w_auto_64")
                if vd2.button(tl("この日の運用を開く / 検索"), key="w_auto_65"):
                    r = next(x for x in v["rows"] if x["day"] == sel_vday)
                    if r["known"] and r["label"] in store.d["diagrams"]:
                        show_saved_diagram(
                            store.d["diagrams"][r["label"]], tl("{0} の運用を表示しています。", r["day"])
                        )
                    else:
                        st.session_state.pending_search = {"train_no": r["trains"][0], "offline": False}
                    st.rerun()

    # ============================================================ TAB 4: 保存済み
    with tabs[3]:
        fc1, fc2, fc3 = st.columns([2, 3, 2])
        with fc1:
            idx_d4 = depot_options.index(st.session_state.dfilter) if st.session_state.dfilter in depot_options else 0
            st.selectbox(
                tl("所属で絞り込み"),
                depot_options,
                index=idx_d4,
                key="dfilter_saved",
                on_change=sync_dfilter,
                args=("dfilter_saved",),
            )
        with fc2:
            st.write("")
            st.write("")
            st.checkbox(tl("その所属の車両が1両でも入る運用を含める"), key="dinclude")

        saved_rows = []
        saved_ids = []
        total_saved = 0
        with store.lock:
            for did, d in sorted(store.d["diagrams"].items(), key=lambda kv: core.natural_key(kv[0])):
                total_saved += 1
                if not depot_ok(did, dindex):
                    continue
                saved_ids.append(did)
                trains = [l["train"] for l in d["legs"] if l["kind"] != "gap"]
                lk = store.d["links"].get(did) or {}
                nt = store.d["notes"].get(f"diagram:{did}")
                link = " ".join(
                    x
                    for x in (
                        tl("入庫 {0}", lk["stable"]) if lk.get("stable") else "",
                        tl("→ 翌日 {0}", lk["next"]) if lk.get("next") else "",
                        (tl("ノート: ") + nt["text"].replace("\n", " / ")[:30]) if nt else "",
                    )
                    if x
                )
                j = dindex.diagram(did) if dindex else None
                mix = tl("・").join(f"{dp} {n}" for dp, n in (j["counts"][:4] if j else []))
                saved_rows.append(
                    {
                        tl("運用"): d["name"],
                        tl("所属(原則)"): core.depot_text(j),
                        tl("入る車両の所属(内訳)"): mix,
                        tl("本数"): len(trains),
                        tl("日数"): d.get("m", ""),
                        tl("更新"): d.get("updated", ""),
                        tl("入庫・翌日・ノート"): link,
                        tl("列車"): " → ".join(trains),
                    }
                )
        fc3.metric(tl("表示件数"), f"{len(saved_rows)} / {total_saved}")
        st.dataframe(pd.DataFrame(saved_rows), use_container_width=True, hide_index=True)

        if saved_ids:
            sc1, sc2, sc3, sc4 = st.columns([2.5, 1, 1, 1.5])
            sel_did = sc1.selectbox(
                tl("操作する運用"),
                saved_ids,
                format_func=lambda x: store.d["diagrams"][x]["name"],
             key="w_auto_38")
            if sc2.button(tl("開く"), type="primary", use_container_width=True, key="w_auto_39"):
                show_saved_diagram(store.d["diagrams"][sel_did], tl("保存済みの運用を表示しています。"))
                st.rerun()
            if sc3.button(tl("削除"), use_container_width=True, key="w_auto_40"):
                store.delete(sel_did)
                st.rerun()
            if sc4.button(tl("ノート・連携へ"), use_container_width=True, key="w_auto_41"):
                st.session_state.note_kind = "diagram"
                st.session_state.note_ident = sel_did
                st.info(tl("「ノート・連携」タブで編集できます。"))

    # ============================================================ TAB 5: 列車一覧
    with tabs[4]:
        tc1, tc2, tc3, tc4, tc5 = st.columns([1.5, 1.2, 2, 1.8, 1.5])
        tq = tc1.text_input(tl("列車・運用"), key="tl_q")
        tscope = tc3.selectbox(tl("範囲"), [TL_DG, TL_ALL], key="tl_scope")
        idx_d5 = depot_options.index(st.session_state.dfilter) if st.session_state.dfilter in depot_options else 0
        tc4.selectbox(
            tl("所属"),
            depot_options,
            index=idx_d5,
            key="dfilter_trains",
            on_change=sync_dfilter,
            args=("dfilter_trains",),
        )

        trows_raw = core.build_train_list(
            store, boards, core.NET.cache, "all" if tscope == TL_ALL else "diagram"
        )
        ttypes = [tl("すべて")] + sorted({r["type"] for r in trows_raw}, key=core.natural_key)
        tsvc = tc2.selectbox(tl("種別"), ttypes, key="tl_svc")

        trows = []
        tl_dg_map = {}
        for r in trows_raw:
            if tsvc != tl("すべて") and r["type"] != tsvc:
                continue
            if tq and tq.strip().upper() not in r["train"] and tq.strip().upper() not in r["dname"].upper():
                continue
            jt = dindex.for_train(r["train"], r["did"] or None) if dindex else None
            others = (
                [d for d, _ in dindex.train(r["train"])["counts"]]
                + ([d for d, _ in dindex.diagram(r["did"])["counts"]] if r["did"] else [])
                if dindex
                else []
            )
            if not depot_pass(jt["depot"] if jt else "", others):
                continue
            ld = r["last_date"]
            last = f"{int(ld[5:7])}/{int(ld[8:10])} {r['last_emu']}" if ld else ""
            tl_dg_map[r["train"]] = r["did"]
            trows.append(
                {
                    tl("列車"): r["train"],
                    tl("種別"): core.train_type_name(r["train"]),
                    tl("運用(保存済み)"): r["dname"],
                    tl("発駅"): r["from"],
                    tl("発"): r["dep"],
                    tl("着駅"): r["to"],
                    tl("着"): r["arr"],
                    tl("所属(原則)"): core.depot_text(jt),
                    tl("最近の充当"): last,
                    tl("照合"): r["check"],
                }
            )
        tc5.metric(tl("列車数"), f"{len(trows)} / {len(trows_raw)}")
        st.dataframe(pd.DataFrame(trows), use_container_width=True, hide_index=True)

        if trows:
            ta1, ta2 = st.columns([2, 4])
            sel_tr13 = ta1.selectbox(tl("開く / 検索する列車"), [r[tl("列車")] for r in trows], key="w_auto_42")
            if ta2.button(tl("この列車の運用を開く / 検索"), key="w_auto_43"):
                did = tl_dg_map.get(sel_tr13, "")
                d = store.d["diagrams"].get(did) if did else None
                if d:
                    show_saved_diagram(d, tl("{train} が入っている運用を表示しています。", train=sel_tr13))
                else:
                    st.session_state.pending_search = {"train_no": sel_tr13}
                st.rerun()

    # ============================================================ TAB 6: 発車表
    with tabs[5]:
        with store.lock:
            line_names = sorted({r.get("name") or eid[:8] for eid, r in store.cache_dict("rails").items()})
        bc1, bc2, bc3, bc4, bc5, bc6, bc7 = st.columns([1.5, 1.5, 1.3, 1.2, 1.3, 1.1, 1.5])
        vline = bc1.selectbox(tl("路線"), [tl("(すべて)")] + line_names, key="w_auto_14")

        st_names = [r["name"] for r in boards.stations() if r["loaded"]]
        if vline != tl("(すべて)"):
            with store.lock:
                kids = next(
                    (
                        [x["kid"] for x in r["stations"] if x["kid"]]
                        for eid, r in store.cache_dict("rails").items()
                        if (r.get("name") or eid[:8]) == vline
                    ),
                    [],
                )
            st_names = [boards.boards[k]["station"] for k in kids if k in boards.boards]

        default_idx = st_names.index(tl("深圳")) if tl("深圳") in st_names else 0
        vst = bc2.selectbox(tl("駅"), st_names, index=default_idx if st_names else None, key="w_auto_15")
        vdir = bc3.selectbox(
            tl("発着"), [tl("すべて"), tl("発"), tl("着"), tl("当駅始発"), tl("当駅終着"), tl("途中停車")]
        , key="w_auto_16")

        kid = next((k for k, b in boards.boards.items() if b["station"] == vst), None) if vst else None
        raw_board_rows = boards.view(kid) if kid else []
        vsvc_opts = [tl("すべて")] + sorted({core.train_type(r["train"]) for r in raw_board_rows})
        vsvc = bc4.selectbox(tl("種別"), vsvc_opts, key="w_auto_17")
        vchk = bc5.selectbox(tl("照合"), [tl("すべて"), tl("未照合"), tl("照合済"), tl("記録なし")], key="w_auto_18")
        vtime = bc6.text_input(tl("時刻から"), placeholder="08:00", key="w_auto_19")
        vq = bc7.text_input(tl("検索"), placeholder="G / 駅名", key="w_auto_20")

        view_rows = []
        board_table_rows = []
        n_todo = n_bad = 0
        for r in raw_board_rows:
            role = r["role"]
            has_dep = role != tl("当駅終着")
            has_arr = role not in (tl("当駅始発"), tl("発車"))
            if (vdir == tl("発") and not has_dep) or (vdir == tl("着") and not has_arr):
                continue
            if vdir in (tl("当駅始発"), tl("当駅終着"), tl("途中停車")) and role != vdir:
                continue
            if vsvc != tl("すべて") and core.train_type(r["train"]) != vsvc:
                continue
            if vtime.strip() and r["time"] < vtime.strip():
                continue
            q_up = vq.strip().upper()
            if q_up and q_up not in r["train"] and q_up not in r["from"] and q_up not in r["to"]:
                continue
            ci = store.check_info(r["train"])
            st_code = ci["status"] if ci else None
            if (
                (vchk == tl("未照合") and ci)
                or (vchk == tl("照合済") and st_code != "ok")
                or (vchk == tl("記録なし") and st_code not in ("novehicle", "notrain"))
            ):
                continue
            n_todo += 0 if ci else 1
            n_bad += 1 if st_code in ("novehicle", "notrain") else 0
            dg = store.find_by_train(r["train"])
            c_today = st.session_state.today_cache.get(dg["id"]) if dg else None
            today_txt = core.prediction_text(c_today[1]["per_train"].get(r["train"])) if c_today else ""

            view_rows.append(r)
            board_table_rows.append(
                {
                    tl("着"): tl("当駅始発") if role == tl("当駅始発") else r["arr"],
                    tl("発"): tl("当駅終着") if role == tl("当駅終着") else r["dep"],
                    tl("列車番号"): r["train"],
                    tl("種別"): core.train_type_name(r["train"]),
                    tl("始発"): r["from"],
                    tl("終着"): r["to"],
                    tl("区分"): role,
                    tl("運用(保存済み)"): dg["name"] if dg else "",
                    tl("照合"): core.check_text(ci),
                    tl("本日の充当"): today_txt,
                    tl("所属(原則)"): core.depot_text(dindex.for_train(r["train"], dg["id"] if dg else None))
                    if dindex
                    else "",
                }
            )

        bb1, bb2, bb3 = st.columns([2.2, 2, 3])
        skip_chk = bb2.checkbox(tl("照合済み・記録なしは飛ばす"), value=True, key="w_auto_21")
        if bb1.button(tl("表示中の列車を一括照合(自動保存)"), use_container_width=True, key="w_auto_22"):
            trains_batch = list(dict.fromkeys(r["train"] for r in view_rows))
            if not trains_batch:
                st.warning(tl("照合する列車がありません。"))
            else:
                days = max(1, min(30, int(st.session_state.days or 10)))
                try:
                    with st.spinner(tl("一括照合を実行中… ({0}本)", len(trains_batch))):
                        bst = core.batch_check(api, trains_batch, store, boards, days, skip_chk)
                except Exception as exc:  # noqa: BLE001
                    st.error(str(exc))
                    bst = None
                if bst:
                    st.success(
                        tl(
                            "保存 {0}件 / 飛ばし {1} / 車両記録なし {2} / 列車記録なし {3} / 通信エラー {4}",
                            bst["saved"],
                            bst["skipped"],
                            bst["novehicle"],
                            bst["notrain"],
                            bst["error"],
                        )
                    )
        if kid:
            bb3.caption(
                tl(
                    "{0}本 / {1}本  (未照合 {n_todo}・記録なし {n_bad})  更新 {2}",
                    len(view_rows),
                    len(raw_board_rows),
                    boards.boards[kid]["update"],
                    n_todo=n_todo,
                    n_bad=n_bad,
                )
            )
        else:
            bb3.caption(tl("取得済みの発車表がありません(「駅の設定」タブで取得)"))

        st.dataframe(pd.DataFrame(board_table_rows), use_container_width=True, hide_index=True)

        # Train Detail Sub-pane
        st.divider()
        board_trains = list(dict.fromkeys(r["train"] for r in view_rows))
        if st.session_state.cur_train and st.session_state.cur_train not in board_trains:
            board_trains.insert(0, st.session_state.cur_train)

        if board_trains:
            cur_idx = (
                board_trains.index(st.session_state.cur_train)
                if st.session_state.cur_train in board_trains
                else 0
            )
            sel_tr = st.selectbox(tl("詳細を表示する列車"), board_trains, index=cur_idx, key="w_auto_44")
            st.session_state.cur_train = sel_tr

            da1, da2, da3, da4, da5 = st.columns(5)
            if da1.button(tl("この列車の運用を検索"), use_container_width=True, key="w_auto_45"):
                st.session_state.pending_search = {"train_no": sel_tr}
                st.rerun()
            if da2.button(tl("充当履歴を取得"), use_container_width=True, key="w_auto_46"):
                try:
                    with st.spinner(tl("{no} の充当履歴を取得中…", no=sel_tr)):
                        st.session_state[f"tr_hist_{sel_tr}"] = api.train(sel_tr)
                except Exception as exc:  # noqa: BLE001
                    st.error(str(exc))
            if da3.button(tl("停車駅を再取得"), use_container_width=True, key="w_auto_47"):
                try:
                    with st.spinner(tl("停車駅を取得中…")):
                        core.get_route(sel_tr, boards, store, force=True)
                except Exception as exc:  # noqa: BLE001
                    st.error(str(exc))
            if da4.button(tl("経由路線を推測"), use_container_width=True, key="w_auto_48"):
                try:
                    with st.spinner(tl("経由路線を推測中…")):
                        rt = core.get_route(sel_tr, boards, store)
                        lres = core.infer_train_lines(rt, store)
                        if lres["lines"]:
                            ltxt = tl("経由路線(推測): ") + " → ".join(
                                tl("{0}({1}〜{2} {3}駅)", l["name"], l["stops"][0], l["stops"][-1], len(l["stops"]))
                                for l in lres["lines"]
                            )
                        else:
                            ltxt = tl("経由路線: 推測できませんでした")
                        st.session_state.lines_text[sel_tr] = ltxt
                except Exception as exc:  # noqa: BLE001
                    st.error(str(exc))
            if da5.button(tl("ノートへ"), use_container_width=True, key="w_auto_49"):
                st.session_state.note_kind = "train"
                st.session_state.note_ident = sel_tr
                st.info(tl("「ノート・連携」タブで編集できます。"))

            if st.session_state.lines_text.get(sel_tr):
                st.info(st.session_state.lines_text[sel_tr])

            rt_data = store.get_route(sel_tr)
            if not rt_data:
                try:
                    rt_data = core.get_route(sel_tr, boards, store)
                except Exception:  # noqa: BLE001
                    rt_data = None

            col_stops, col_hist = st.columns([2, 1])
            with col_stops:
                if rt_data:
                    st.caption(tl("停車駅 {0}(route API・{1})", len(rt_data["stops"]), rt_data.get("fetched", "")))
                    srows = [
                        {
                            "#": i,
                            tl("停車駅"): x["name"] + (f" ({x['lname']})" if x.get("lname") else ""),
                            tl("着"): x["arr"],
                            tl("発"): x["dep"],
                            tl("停車"): "" if x["stay"] is None else tl("{0}分", x["stay"]),
                            tl("所要"): x["travel_txt"],
                            tl("区分"): x["role"],
                        }
                        for i, x in enumerate(rt_data["stops"], 1)
                    ]
                else:
                    bstops = boards.stops(sel_tr)
                    st.caption(tl("停車駅 {0}(取得済みの発着表から)", len(bstops)))
                    srows = [
                        {
                            "#": i,
                            tl("停車駅"): x["station"],
                            tl("着"): x["arr"],
                            tl("発"): x["dep"],
                            tl("区分"): x["role"],
                        }
                        for i, x in enumerate(bstops, 1)
                    ]
                st.dataframe(pd.DataFrame(srows), use_container_width=True, hide_index=True)

            with col_hist:
                tr_hist = st.session_state.get(f"tr_hist_{sel_tr}", [])
                st.caption(tl("充当(新しい順)"))
                if tr_hist:
                    hrows = [
                        {tl("日時"): r["date"].strftime("%m-%d %H:%M"), tl("車両"): r["emu"]}
                        for r in reversed(tr_hist[-15:])
                    ]
                    st.dataframe(pd.DataFrame(hrows), use_container_width=True, hide_index=True)

    # ============================================================ TAB 7: 本日の充当
    with tabs[6]:
        td1, td2, td3 = st.columns([2.2, 2, 4])
        if td1.button(tl("本日の充当を更新(保存済みの全運用)"), type="primary", use_container_width=True, key="w_auto_23"):
            with store.lock:
                diagrams_all = list(store.d["diagrams"].values())
            if not diagrams_all:
                st.warning(tl("保存済みの運用がありません。先に運用を保存してください。"))
            else:
                api.invalidate("train/")
                prog = st.progress(0.0, text=tl("本日の充当を取得中…"))
                try:
                    for i, d in enumerate(diagrams_all, 1):
                        prog.progress(i / len(diagrams_all), text=f"{i}/{len(diagrams_all)} {d['name']}")
                        pred = core.predict_diagram_today(api, d)
                        st.session_state.today_cache[d["id"]] = (time.time(), pred)
                    prog.empty()
                    st.rerun()
                except Exception as exc:  # noqa: BLE001
                    prog.empty()
                    st.error(str(exc))

        idx_d7 = depot_options.index(st.session_state.dfilter) if st.session_state.dfilter in depot_options else 0
        td2.selectbox(
            tl("所属"),
            depot_options,
            index=idx_d7,
            key="dfilter_today",
            on_change=sync_dfilter,
            args=("dfilter_today",),
            label_visibility="collapsed",
        )
        td3.caption(tl("運用に今日すでに充当記録のある列車があれば、同じ運用の他の列車の車両を推定します。"))

        with store.lock:
            diagrams_sorted = sorted(store.d["diagrams"].items(), key=lambda kv: core.natural_key(kv[0]))
        nd = core.next_day_map(store, boards)
        preds = {
            did: st.session_state.today_cache[did][1]
            for did, _ in diagrams_sorted
            if did in st.session_state.today_cache
        }
        assigned = {p["emu"] for p in preds.values() if p["emu"]}

        rows9 = []
        for did, d in diagrams_sorted:
            if not depot_ok(did, dindex):
                continue
            m = nd.get(did, {})
            nxt = m.get("next", "") + (f" ({m['source']})" if m.get("next") and m.get("source") else "")
            dtxt = core.depot_text(dindex.diagram(did)) if dindex else ""
            p = preds.get(did)
            if not p:
                rows9.append(
                    {
                        tl("運用"): d["name"],
                        tl("車両(今日)[所属]"): "",
                        tl("状態"): tl("未取得"),
                        tl("走行済み"): "",
                        tl("根拠(記録のある列車)"): "",
                        tl("次の列車"): "",
                        tl("入庫駅"): m.get("stable", ""),
                        tl("翌日の運用"): nxt,
                        tl("所属(原則)"): dtxt,
                        tl("候補(今日まだ記録のない運用)"): "",
                    }
                )
                continue
            state = (
                tl("競合あり")
                if p["conflict"]
                else tl("未走行")
                if not p["emu"]
                else tl("全て走行済み")
                if not p["next"]
                else tl("走行中")
            )
            evi = " ".join(f"{e['train']} {e['time']}" for e in p["evidence"][-4:])
            emu_txt, cand = p["emu"] or "—", ""
            if p["emu"] and dindex and dindex.vehicle_depot(p["emu"]):
                emu_txt += f" [{dindex.vehicle_depot(p['emu'])}]"
            if not p["emu"] and dindex:
                cs = core.candidate_vehicles(dindex, did, exclude=assigned)
                cand = tl("・").join(f"{e}" + (tl("({n}日)", n=n) if n else "") for e, n in cs)
            rows9.append(
                {
                    tl("運用"): d["name"],
                    tl("車両(今日)[所属]"): emu_txt,
                    tl("状態"): state,
                    tl("走行済み"): f"{len(p['done'])}/{p['total']}",
                    tl("根拠(記録のある列車)"): evi,
                    tl("次の列車"): f"{p['next']} ({p['next_time']})" if p["next"] else "—",
                    tl("入庫駅"): m.get("stable", ""),
                    tl("翌日の運用"): nxt,
                    tl("所属(原則)"): dtxt,
                    tl("候補(今日まだ記録のない運用)"): cand,
                }
            )
        st.dataframe(pd.DataFrame(rows9), use_container_width=True, hide_index=True)

        st.markdown(f"**{tl('明日の充当(予想): 今日の運用の車両が、日をまたぐ連携で明日入る運用')}**")
        rows9b = [
            {
                tl("明日の運用"): store.d["diagrams"][b]["name"],
                tl("車両(予想)"): x["emu"],
                tl("もとの運用(今日)"): core.diagram_name(x["from"])
                + (tl("  【競合あり】") if x["conflict"] else ""),
            }
            for b, x in sorted(core.tomorrow_assignments(nd, preds).items(), key=lambda kv: core.natural_key(kv[0]))
        ]
        st.dataframe(pd.DataFrame(rows9b), use_container_width=True, hide_index=True)

    # ============================================================ TAB 8: ノート・連携
    with tabs[7]:
        KINDS = {"diagram": tl("運用"), "train": tl("列車"), "vehicle": tl("車両")}
        nd_map = core.next_day_map(store, boards)
        with store.lock:
            notes_dict = dict(store.d["notes"])
            diagrams_list = sorted(store.d["diagrams"].items(), key=lambda kv: core.natural_key(kv[0]))

        short = lambda t: t.replace("\n", " / ")[:40]
        n_left, n_right = st.columns([3, 2])
        with n_left:
            nrows = []
            for did, d in diagrams_list:
                m = nd_map.get(did, {})
                nt = notes_dict.get(f"diagram:{did}")
                nxt = m.get("next", "") + (f" ({m['source']})" if m.get("next") and m.get("source") else "")
                nrows.append(
                    {
                        tl("種類"): tl("運用"),
                        tl("対象"): d["name"],
                        tl("出庫駅"): m.get("start", ""),
                        tl("入庫駅"): m.get("stable", ""),
                        tl("翌日の運用"): nxt,
                        tl("ノート"): short(nt["text"]) if nt else "",
                    }
                )
            for key, rec in sorted(
                notes_dict.items(),
                key=lambda kv: (kv[0].partition(":")[0], core.natural_key(kv[0].partition(":")[2])),
            ):
                k, _, ident = key.partition(":")
                if k != "diagram":
                    nrows.append(
                        {
                            tl("種類"): KINDS.get(k, k),
                            tl("対象"): ident,
                            tl("出庫駅"): "",
                            tl("入庫駅"): "",
                            tl("翌日の運用"): "",
                            tl("ノート"): short(rec["text"]),
                        }
                    )
            st.dataframe(pd.DataFrame(nrows), use_container_width=True, hide_index=True)

        with n_right:
            rk = st.selectbox(
                tl("種類"),
                list(KINDS.keys()),
                index=list(KINDS.keys()).index(st.session_state.note_kind),
                format_func=lambda k: KINDS[k],
             key="w_auto_50")
            st.session_state.note_kind = rk
            rident = st.text_input(tl("対象(運用・列車・車両)"), value=st.session_state.note_ident, key="w_auto_51")
            ident_norm = core.diagram_id(rident.strip()) if rk == "diagram" else rident.strip()
            st.session_state.note_ident = ident_norm

            if ident_norm:
                nt_cur = store.get_note(rk, ident_norm)
                note_body = st.text_area(tl("ノート"), value=nt_cur["text"] if nt_cur else "", height=140, key="w_auto_66")
                stable_val = ""
                next_val = ""
                if rk == "diagram":
                    lk_cur = store.get_link(ident_norm) or {}
                    m_cur = nd_map.get(ident_norm, {})
                    st.caption(
                        tl("自動: 出庫 {0} / 入庫 {1}", m_cur.get("start") or "—", m_cur.get("stable_auto") or "—")
                    )
                    stable_val = st.text_input(tl("入庫駅"), value=lk_cur.get("stable", ""), key="w_auto_77")
                    nxt_opts = [tl("(自動: 実績)")] + [d["name"] for _, d in diagrams_list]
                    cur_nxt = lk_cur.get("next") or tl("(自動: 実績)")
                    if cur_nxt not in nxt_opts:
                        nxt_opts.append(cur_nxt)
                    next_val = st.selectbox(tl("翌日の運用"), nxt_opts, index=nxt_opts.index(cur_nxt), key="w_auto_78")

                nb1, nb2 = st.columns(2)
                if nb1.button(tl("保存"), type="primary", use_container_width=True, key="w_auto_67"):
                    store.set_note(rk, ident_norm, note_body, flush=False)
                    if rk == "diagram":
                        store.set_link(
                            ident_norm,
                            stable=stable_val,
                            nxt="" if next_val.startswith(tl("(自動")) else next_val,
                            flush=False,
                        )
                    store.flush()
                    st.success(tl("ノート・連携を保存しました: {0} {ident}", KINDS[rk], ident=ident_norm))
                    st.rerun()
                if nb2.button(tl("ノートと連携を消す"), use_container_width=True, key="w_auto_68"):
                    store.set_note(rk, ident_norm, "", flush=False)
                    if rk == "diagram":
                        store.set_link(ident_norm, "", "", flush=False)
                    store.flush()
                    st.rerun()

    # ============================================================ TAB 9: 車両DB
    with tabs[8]:
        sub_veh, sub_rules = st.tabs([tl("車両"), tl("運用・列車の所属(原則)")])
        with sub_veh:
            known = core.known_vehicles(store, core.NET.cache)
            vuse = core.vehicle_usage(store)
            db = store.d["vehicles"]
            depots = store.depot_names()
            models = sorted({(db.get(e) or {}).get("model") or core.emu_model(e) for e in known})

            vf1, vf2, vf3 = st.columns([1.5, 1.5, 2])
            fd = vf1.selectbox(tl("所属"), [tl("すべて"), tl("(未登録)")] + depots, key="w_auto_52")
            fm = vf2.selectbox(tl("形式"), [tl("すべて")] + models, key="w_auto_53")
            fq = vf3.text_input(tl("検索"), placeholder="CR400 / 動車所", key="w_auto_54")

            # Bulk, Site, CSV tools
            vb1, vb2, vb3, vb4 = st.columns(4)
            with vb1.popover(tl("まとめて登録…"), use_container_width=True):
                b_txt = st.text_area(tl("車両一覧(空白・改行・カンマ区切り)"), height=100, key="w_auto_69")
                b_dep = st.text_input(tl("所属(動車所)"), key="bulk_dep")
                b_bur = st.text_input(tl("路局"), key="bulk_bur")
                b_car = st.text_input(tl("両数"), key="bulk_car")
                b_tag = st.text_input(tl("タグ"), key="bulk_tag")
                b_not = st.text_input(tl("備考"), key="bulk_not")
                if st.button(tl("登録"), key="bulk_save"):
                    emus = core.parse_emu_list(b_txt)
                    if emus:
                        store.set_vehicles(
                            emus,
                            {"depot": b_dep, "bureau": b_bur, "cars": b_car, "tags": b_tag, "note": b_not},
                        )
                        st.success(tl("{0}両を車両DBに登録しました。", len(emus)))
                        st.rerun()

            with vb2.popover(tl("サイトから取得…"), use_container_width=True):
                kinds = list(core.PASSEARCH_KINDS.items())
                sk_label = st.selectbox(tl("検索の種類"), [n for _, n in kinds], key="w_auto_70")
                sk_kw = st.text_input(tl("キーワード"), placeholder="CR200J / 济南局集团", key="w_auto_71")
                sk_ov = st.checkbox(tl("既存の路局・所属・両数を上書き"), key="w_auto_72")
                sk_fc = st.checkbox(tl("キャッシュを使わず再取得"), key="w_auto_73")
                if st.button(tl("取得"), key="site_fetch"):
                    kind = next(k for k, n in kinds if n == sk_label)
                    try:
                        with st.spinner(tl("車両DBのサイトから取得中…")):
                            srows = core.fetch_passearch(kind, sk_kw.strip(), force=sk_fc)
                            imp = core.import_passearch(store, srows, overwrite=sk_ov)
                        st.success(
                            tl(
                                "車両DBに読み込みました: {0}両(新規 {1}・更新 {2}・変更なし {3})",
                                len(srows),
                                imp["new"],
                                imp["updated"],
                                imp["unchanged"],
                            )
                        )
                        st.rerun()
                    except Exception as exc:  # noqa: BLE001
                        st.error(str(exc))

            with vb3.popover(tl("CSV読込…"), use_container_width=True):
                up_csv = st.file_uploader(tl("車両DB CSV"), type=["csv"], key="w_auto_74")
                if up_csv and st.button(tl("インポート実行"), key="w_auto_79"):
                    imp_r = core.import_vehicles_csv(store, up_csv.getvalue().decode("utf-8-sig"))
                    st.success(
                        tl("読み込みました: 新規 {0}両・更新 {1}両・飛ばした行 {2}", imp_r["new"], imp_r["updated"], imp_r["skipped"])
                    )
                    st.rerun()

            vb4.download_button(
                tl("CSV書出…"),
                data=core.vehicles_csv(store, core.NET.cache).encode("utf-8-sig"),
                file_name="vehicles.csv",
                mime="text/csv",
                use_container_width=True,
             key="w_auto_55")

            vdb_rows = []
            filtered_emus = []
            for emu in known:
                v_rec = db.get(emu) or {}
                model = v_rec.get("model") or core.emu_model(emu)
                dep = v_rec.get("depot", "")
                if (
                    (fd == tl("(未登録)") and dep)
                    or (fd not in (tl("すべて"), tl("(未登録)")) and dep != fd)
                    or (fm != tl("すべて") and model != fm)
                ):
                    continue
                if fq and not any(
                    fq.strip().upper() in x.upper() for x in (emu, dep, v_rec.get("tags", ""), v_rec.get("note", ""))
                ):
                    continue
                filtered_emus.append(emu)
                u = vuse.get(emu)
                top = u["diagrams"].most_common(1)[0] if u and u["diagrams"] else None
                vdb_rows.append(
                    {
                        tl("車両"): emu,
                        tl("形式"): model,
                        tl("所属"): dep,
                        tl("路局"): v_rec.get("bureau", ""),
                        tl("両数"): v_rec.get("cars", ""),
                        tl("実績(日)"): u["days"] if u else 0,
                        tl("よく入る運用"): tl("{0} {1}日", core.diagram_label(top[0]), top[1]) if top else "",
                        tl("備考"): (v_rec.get("note", "") or "").replace("\n", " / ")[:30],
                    }
                )

            vl, vr = st.columns([3, 2])
            with vl:
                st.caption(
                    tl(
                        "{shown}/{0}両 (登録{1}・未登録{2})",
                        len(known),
                        len(db),
                        sum(1 for e in known if e not in db),
                        shown=len(vdb_rows),
                    )
                )
                st.dataframe(pd.DataFrame(vdb_rows), use_container_width=True, hide_index=True)

            with vr:
                edit_choices = filtered_emus or known
                if st.session_state.vdb_sel and st.session_state.vdb_sel not in edit_choices:
                    edit_choices = [st.session_state.vdb_sel] + edit_choices
                if edit_choices:
                    idx_v = (
                        edit_choices.index(st.session_state.vdb_sel)
                        if st.session_state.vdb_sel in edit_choices
                        else 0
                    )
                    sel_emu = st.selectbox(tl("編集する車両"), edit_choices, index=idx_v, key="w_auto_80")
                    st.session_state.vdb_sel = sel_emu
                    v_cur = store.get_vehicle(sel_emu) or {}
                    e_mod = st.text_input(tl("形式"), value=v_cur.get("model") or core.emu_model(sel_emu), key="w_auto_81")
                    e_dep = st.text_input(tl("所属(動車所)"), value=v_cur.get("depot", ""), key="w_auto_82")
                    e_bur = st.text_input(tl("路局"), value=v_cur.get("bureau", ""), key="w_auto_83")
                    e_car = st.text_input(tl("両数"), value=v_cur.get("cars", ""), key="w_auto_84")
                    e_sin = st.text_input(tl("配属日"), value=v_cur.get("since", ""), key="w_auto_85")
                    e_tag = st.text_input(tl("タグ"), value=v_cur.get("tags", ""), key="w_auto_86")
                    e_not = st.text_area(tl("備考"), value=v_cur.get("note", ""), height=80, key="w_auto_87")

                    eb1, eb2 = st.columns(2)
                    if eb1.button(tl("保存"), key="vdb_save_btn", type="primary", use_container_width=True):
                        store.set_vehicle(
                            sel_emu,
                            {
                                "model": e_mod,
                                "depot": e_dep,
                                "bureau": e_bur,
                                "cars": e_car,
                                "since": e_sin,
                                "tags": e_tag,
                                "note": e_not.strip("\n"),
                            },
                        )
                        st.success(tl("車両DBに保存しました: {0}", sel_emu))
                        st.rerun()
                    if eb2.button(tl("DBから消す"), key="vdb_del_btn", use_container_width=True):
                        store.delete_vehicle(sel_emu)
                        st.rerun()

        with sub_rules:
            rc1, rc2, rc3, rc4, rc5 = st.columns([1.2, 1.5, 1.8, 2, 1.5])
            rk_type = rc1.selectbox(tl("種類"), ["train", "diagram"], format_func=lambda x: tl("列車") if x == "train" else tl("運用"), key="w_auto_56")
            rk_target = rc2.text_input(tl("対象"), key="w_auto_57")
            rk_depot = rc3.text_input(tl("所属"), key="w_auto_58")
            rk_note = rc4.text_input(tl("メモ"), key="w_auto_59")
            with rc5:
                st.write("")
                st.write("")
                if st.button(tl("追加・更新"), use_container_width=True, key="w_auto_75"):
                    tgt = rk_target.strip().upper() if rk_type == "train" else core.diagram_id(rk_target)
                    if tgt and rk_depot.strip():
                        store.set_rule(rk_type, tgt, rk_depot.strip(), rk_note)
                        st.rerun()

            idx_r = core.DepotIndex(store, core.NET.cache)
            cnt_fn = lambda j: tl("・").join(f"{d} {n}" for d, n in j["counts"]) + (
                tl("・(未登録 {0})", j["unknown"]) if j["unknown"] else ""
            )
            rrows = []
            with store.lock:
                rules_all = dict(store.d["rules"])
                diags_all = sorted(store.d["diagrams"].items(), key=lambda kv: core.natural_key(kv[0]))
            for key, rule in sorted(
                rules_all.items(), key=lambda kv: (kv[0].partition(":")[0], core.natural_key(kv[0].partition(":")[2]))
            ):
                k, _, tgt = key.partition(":")
                j = idx_r.train(tgt) if k == "train" else idx_r.diagram(tgt)
                rrows.append(
                    {
                        tl("種類"): tl("列車") if k == "train" else tl("運用"),
                        tl("対象"): tgt if k == "train" else core.diagram_name(tgt),
                        tl("所属(原則)"): rule["depot"],
                        tl("根拠"): tl("規則"),
                        tl("実績"): j["share"],
                        tl("充当した車両の所属の内訳"): cnt_fn(j),
                        tl("メモ"): rule.get("note", ""),
                    }
                )
            for did, d in diags_all:
                if f"diagram:{did}" in rules_all:
                    continue
                j = idx_r.diagram(did)
                rrows.append(
                    {
                        tl("種類"): tl("運用"),
                        tl("対象"): d["name"],
                        tl("所属(原則)"): j["depot"] or "—",
                        tl("根拠"): j["source"],
                        tl("実績"): j["share"],
                        tl("充当した車両の所属の内訳"): cnt_fn(j),
                        tl("メモ"): "",
                    }
                )
            st.dataframe(pd.DataFrame(rrows), use_container_width=True, hide_index=True)

    # ============================================================ TAB 10: 駅の設定
    with tabs[9]:
        st_list = boards.stations()
        st_rows = [
            {
                tl("使用"): ("✓" if r["enabled"] else "") if r["loaded"] else "",
                tl("駅名"): r["name"],
                tl("状態"): tl("取得済み") if r["loaded"] else tl("未取得"),
                tl("本数"): r["count"] or "",
                tl("更新"): r["update"],
                tl("駅ID"): r["kid"],
            }
            for r in st_list
        ]
        st.dataframe(pd.DataFrame(st_rows), use_container_width=True, hide_index=True)

        kid_map = {r["kid"]: f"{r['name']} ({r['kid'][:8]})" for r in st_list}
        sel_kids = st.multiselect(tl("操作する駅を選択(複数可)"), list(kid_map.keys()), format_func=lambda k: kid_map[k], key="w_auto_24")

        sb1, sb2, sb3, sb4, sb5, sb6 = st.columns(6)
        if sb1.button(tl("選択した駅を取得/更新"), type="primary", use_container_width=True, key="w_auto_25"):
            if sel_kids:
                fetch_boards_sync(boards, sel_kids)
                st.rerun()
        if sb2.button(tl("使用 ON/OFF"), use_container_width=True, key="w_auto_26"):
            for k in sel_kids:
                b = boards.boards.get(k)
                if b:
                    boards.set_enabled(k, not b.get("enabled", True))
            st.rerun()
        if sb3.button(tl("取得済みを削除"), use_container_width=True, key="w_auto_27"):
            for k in sel_kids:
                if k in boards.boards:
                    boards.remove(k)
            st.rerun()

        with sb4.popover(tl("駅名で検索して追加…"), use_container_width=True):
            skw = st.text_input(tl("駅名(例: 常平)"), key="w_auto_60")
            if st.button(tl("検索"), key="st_search_btn") and skw.strip():
                try:
                    with st.spinner(tl("「{0}」を検索中…", skw.strip())):
                        st.session_state.station_search_res = core.search_stations(skw.strip())
                except Exception as exc:  # noqa: BLE001
                    st.error(str(exc))
            if st.session_state.station_search_res:
                sres = st.session_state.station_search_res
                smap = {r["kid"]: f"{r['name']} ({r['kid'][:8]})" for r in sres}
                spicked = st.multiselect(tl("追加する駅"), list(smap.keys()), format_func=lambda k: smap[k], key="w_auto_76")
                if st.button(tl("追加して取得"), key="st_add_picked") and spicked:
                    for r in sres:
                        if r["kid"] in spicked:
                            boards.known[r["kid"]] = r["name"]
                    fetch_boards_sync(boards, spicked)
                    st.session_state.station_search_res = []
                    st.rerun()

        with sb5.popover(tl("駅ID/URLで追加…"), use_container_width=True):
            raw_kid = st.text_input(tl("駅ID(32桁)またはURL"), key="w_auto_61")
            if st.button(tl("追加して取得"), key="st_add_url"):
                kid_parsed = core.BoardSet.parse_kid(raw_kid)
                if not kid_parsed:
                    st.error(tl("32桁の駅IDが見つかりません。"))
                else:
                    boards.known.setdefault(kid_parsed, kid_parsed[:8])
                    fetch_boards_sync(boards, [kid_parsed])
                    st.rerun()

        with sb6.popover(tl("路線から駅を選ぶ…"), use_container_width=True):
            render_line_selector(store, boards)


def render_line_selector(store, boards):
    name2kid = {}
    for r in boards.stations():
        name2kid.setdefault(r["name"], r["kid"])
    base_st = st.selectbox(tl("基準の駅"), list(name2kid.keys()), key="w_auto_1")
    if st.button(tl("路線を調べる"), key="find_lines_btn") and base_st:
        try:
            res = core.get_station_lines(name2kid[base_st], store)
            st.session_state.line_dialog_lines = res["lines"]
        except Exception as exc:  # noqa: BLE001
            st.error(str(exc))

    url_in = st.text_input(tl("路線/駅 URLまたはID"), key="line_url_in")
    if st.button(tl("開く"), key="open_line_url_btn") and url_in.strip():
        kind, ident = core.parse_ids(url_in)
        if ident:
            try:
                if kind == "geo":
                    res = core.get_station_lines(ident, store)
                    st.session_state.line_dialog_lines = res["lines"]
                else:
                    r = core.get_line(ident, store)
                    st.session_state.line_dialog_stations = r["stations"]
                    st.session_state.line_dialog_eid = ident
            except Exception as exc:  # noqa: BLE001
                st.error(str(exc))

    if st.session_state.line_dialog_lines:
        l_opts = {l["eid"]: l["name"] for l in st.session_state.line_dialog_lines if l["eid"]}
        sel_eid = st.selectbox(tl("路線を選択"), list(l_opts.keys()), format_func=lambda e: l_opts[e], key="w_auto_28")
        if st.button(tl("この路線の駅一覧を取得"), key="load_line_sts"):
            try:
                r = core.get_line(sel_eid, store)
                st.session_state.line_dialog_stations = r["stations"]
                st.session_state.line_dialog_eid = sel_eid
            except Exception as exc:  # noqa: BLE001
                st.error(str(exc))

    if st.session_state.line_dialog_stations:
        sts_with_id = [x for x in st.session_state.line_dialog_stations if x["kid"]]
        st_opts = {x["kid"]: f"{x['name']} ({x['mileage']})" for x in sts_with_id}
        picked_kids = st.multiselect(tl("取得する駅"), list(st_opts.keys()), format_func=lambda k: st_opts[k], key="w_auto_29")
        if st.button(tl("選んだ駅の発着表を取得"), key="fetch_line_sts") and picked_kids:
            for x in sts_with_id:
                if x["kid"] in picked_kids:
                    boards.known[x["kid"]] = x["name"]
            fetch_boards_sync(boards, picked_kids)
            st.rerun()


def render_settings_popover(store):
    net = core.NET
    s = net.settings
    vs = {}
    for cat, label in core.CATEGORY_LABELS.items():
        vs[cat] = st.number_input(f"{label} ({tl('時間')})", value=float(s.hours(cat)), min_value=0.0, key=f"set_{cat}")
    v_int = st.number_input(f"{tl('最小間隔')} ({tl('秒')})", value=float(s.d["interval"]), min_value=0.0, step=0.1, key="w_auto_2")
    v_xl = st.number_input(f"{tl('Excel日数')}", value=int(s.d.get("excel_days", 31)), min_value=0, step=1, key="w_auto_3")
    v_wk = st.number_input(tl("一括照合並行数"), value=int(s.d.get("batch_workers", 4)), min_value=1, max_value=16, step=1, key="w_auto_4")
    v_sh = st.number_input(f"{tl('所属(原則)割合')} (%)", value=float(s.d.get("depot_share", 0.6) * 100), min_value=10.0, max_value=100.0, key="w_auto_5")
    v_dm = st.number_input(tl("所属(原則)最小件数"), value=int(s.d.get("depot_min", 3)), min_value=1, max_value=100, step=1, key="w_auto_6")
    v_off = st.checkbox(tl("保存データだけを使う(通信しない)"), value=bool(s.d["offline"]), key="w_auto_7")
    v_alw = st.checkbox(tl("保存データがあっても、いつも通信する"), value=bool(s.d["always_network"]), key="w_auto_8")

    if st.button(tl("保存"), key="save_settings_btn", type="primary"):
        s.d["max_age_hours"].update({c: float(v) for c, v in vs.items()})
        s.d["interval"] = float(v_int)
        s.d["offline"] = v_off
        s.d["always_network"] = v_alw
        s.d["excel_days"] = int(v_xl)
        s.d["batch_workers"] = int(v_wk)
        s.d["depot_share"] = float(v_sh) / 100.0
        s.d["depot_min"] = int(v_dm)
        s.save()
        st.success(tl("取得間隔の設定を保存しました。"))


if __name__ == "__main__":
    main()
