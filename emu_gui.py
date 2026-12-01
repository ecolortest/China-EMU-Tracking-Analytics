"""emu_gui.py ― 列車番号から運用を検索・保存・Excel出力するGUI
起動: python emu_gui.py   (Excel出力には  pip install openpyxl  が必要)
"""
import copy
import os
import queue
import subprocess
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

import emu_core as core
import emu_excel
import i18n
from i18n import tl

APP_DIR = os.path.dirname(os.path.abspath(__file__))
STORE_PATH = os.path.join(APP_DIR, "emu_data.json")
BOARDS_PATH = os.path.join(APP_DIR, "boards.json" if i18n.data_locale() == "jajp" else f"boards_{i18n.data_locale()[:2]}.json")   # 駅名(データ)の言語ごとに別のファイル。英語とインドネシア語は、同じ駅名(enus)なので、boards_en.json を共有する
SEED_BOARDS_PATH = os.path.join(APP_DIR, "boards.json") if i18n.data_locale() != "jajp" else None   # 別の言語のデータで初めて使うとき、日本語の発車表の駅の一覧を引き継ぐ
LEGACY_BOARD_PATH = os.path.join(APP_DIR, "departure_board.json")   # 旧版
CACHE_PATH = os.path.join(APP_DIR, "http_cache.sqlite")               # URLから取得した情報と、車両・列車の記録(すべて保存)
SETTINGS_PATH = os.path.join(APP_DIR, "settings.json")                # 取得間隔などの設定


DEPOT_ALL, DEPOT_NONE = tl("すべて"), tl("(所属不明)")          # 所属の絞り込みの、特別な選択肢
TL_DG, TL_ALL = tl("運用に入っている列車"), tl("すべて(照合済み・発車表を含む)")      # 列車一覧の範囲


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(tl("中国EMU 運用検索"))
        self.geometry("1150x740")
        self.minsize(950, 580)
        self.store = core.Store(STORE_PATH)
        self.boards = core.BoardSet.load(BOARDS_PATH, LEGACY_BOARD_PATH if i18n.data_locale() == "jajp" else None, SEED_BOARDS_PATH)
        core.NET.configure(CACHE_PATH, SETTINGS_PATH)       # 保存先(取得した情報)と、取得間隔の設定
        self.api = core.Api(records=core.NET.cache)
        self._net_txt = ""
        self._dindex = None         # 所属(原則)の判定の索引(車両DB・規則・記録が変わるまで使い回す)
        self._vdb_dirty = True      # 「車両DB」タブは、開いたときに読み込む(起動を重くしない)
        self._vsel = None           # 車両DBで選んでいる車両
        self.result = None          # いま表示している検索結果(未保存)
        self.veh = None             # いま表示している車両履歴(未保存)
        self.veh_rows = []
        self.view_rows = []         # 発車表(表示)の行
        self.cur_train = None       # 発車表で選んでいる列車
        self._route_pending = set() # 停車駅(route)を取得中の列車
        self._stop_src = ""
        self.today_cache = {}       # 運用ID -> (取得時刻, 本日の充当の推定)
        self._today_pending = set()
        self._lines_text = {}       # 列車番号 -> 経由路線の推測(文字)
        self._board_listeners = []  # 発車表の取得・削除のあとに呼ぶ関数
        self.q = queue.Queue()
        self.busy = False
        self.cancel = threading.Event()      # 一括照合の中止
        self._view_dirty = False
        self._build()
        self._refresh_saved()  # also refreshes notes / next-day links
        self._refresh_boards()
        self._refresh_today_tab()
        loaded = sum(1 for b in self.boards.boards.values())
        self._update_status(tl("準備完了。列車番号を入れて検索してください。") if loaded else
                            tl("発車表が未取得です。「駅の設定」タブで駅を選んで取得すると、駅名と発時刻が入り、「発車表」タブで見られます。"))
        self._poll_id = self.after(100, self._poll)
        self._excel_job = None
        if getattr(self.boards, "seed_kids", None):
            self.after(400, self._offer_seed_boards)

    def destroy(self):
        try:
            self.after_cancel(self._poll_id)          # 閉じたあとに、定期処理が残らないようにする
        except (AttributeError, tk.TclError):
            pass
        if getattr(self, "_excel_job", None):         # Excel出力の途中で閉じたら、出力の子プロセスも止める
            self._excel_job.cancel()
            self._excel_job = None
        super().destroy()

    # ------------------------------------------------------------ 画面
    def _tree(self, parent, cols, spec, **kw):
        tv = ttk.Treeview(parent, columns=cols, show="headings", **kw)
        for c, t, w, a in spec:
            tv.heading(c, text=t)
            tv.column(c, width=w, anchor=a)
        sb = ttk.Scrollbar(parent, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        tv.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        return tv

    def _build(self):
        style = ttk.Style(self)
        # Tk 8.6.9 の Treeview タグ色が効かない不具合の回避
        def fixed(opt):
            return [e for e in style.map("Treeview", query_opt=opt) if e[:2] != ("!disabled", "!selected")]
        style.map("Treeview", foreground=fixed("foreground"), background=fixed("background"))

        top = ttk.Frame(self, padding=8)
        top.pack(fill="x")
        ttk.Label(top, text=tl("列車番号")).pack(side="left")
        self.var_train = tk.StringVar()
        ent = ttk.Entry(top, textvariable=self.var_train, width=12)
        ent.pack(side="left", padx=4)
        ent.bind("<Return>", lambda e: self.on_search())
        ent.focus_set()
        self.btn_search = ttk.Button(top, text=tl("検索"), command=self.on_search)
        self.btn_search.pack(side="left", padx=2)
        ttk.Label(top, text=tl("調べる日数")).pack(side="left", padx=(14, 2))
        self.var_days = tk.IntVar(value=10)
        ttk.Spinbox(top, from_=1, to=30, textvariable=self.var_days, width=4).pack(side="left")
        self.var_offline = tk.BooleanVar(value=True)
        ttk.Checkbutton(top, text=tl("保存済みを優先"), variable=self.var_offline).pack(side="left", padx=14)
        self.btn_board = ttk.Button(top, text=tl("発車表を更新"), command=self.on_board_refresh_all)
        self.btn_board.pack(side="right")
        self.var_lang = tk.StringVar(value=i18n.LANGS[i18n.LANG])                      # 表示言語(変えると、再起動して反映する)
        self.cb_lang = ttk.Combobox(top, textvariable=self.var_lang, values=list(i18n.LANGS.values()), state="readonly", width=16)
        self.cb_lang.pack(side="right", padx=(0, 10))
        self.cb_lang.bind("<<ComboboxSelected>>", lambda e: self.on_language())
        ttk.Label(top, text=tl("言語")).pack(side="right", padx=(0, 4))

        self.lbl_summary = ttk.Label(self, text="", padding=(10, 2), font=("", 11, "bold"))
        self.lbl_summary.pack(fill="x")

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=8, pady=4)
        self.nb = nb

        # --- 運用一覧
        f1 = ttk.Frame(nb)
        nb.add(f1, text=tl("運用一覧"))
        self.tv = self._tree(f1, ("no", "train", "from", "dep", "to", "rec", "n", "state"), [
            ("no", tl("順"), 40, "e"), ("train", tl("列車番号"), 100, "center"), ("from", tl("発駅"), 120, "center"),
            ("dep", tl("発時刻"), 70, "center"), ("to", tl("着駅"), 120, "center"), ("rec", tl("到着(記録)"), 90, "center"),
            ("n", tl("確認"), 70, "center"), ("state", tl("状態"), 190, "w")], selectmode="browse")
        self.tv.tag_configure("gap", background="#FFF2CC")
        self.tv.tag_configure("est", background="#FCE4D6")
        self.tv.bind("<Double-1>", lambda e: self.on_leg_dblclick())

        # --- 充当車両(日別)
        f2 = ttk.Frame(nb)
        nb.add(f2, text=tl("充当車両(日別)"))
        self.tv2 = self._tree(f2, ("day", "emu", "match", "memo", "cnt", "seq"), [
            ("day", tl("運用日"), 90, "center"), ("emu", tl("車両"), 110, "center"), ("match", tl("一致"), 60, "center"),
            ("memo", tl("備考"), 130, "w"), ("cnt", tl("本数"), 50, "center"), ("seq", tl("その日の列車 (ダブルクリックで車両履歴)"), 600, "w")])
        self.tv2.tag_configure("partial", foreground="#B45F06")
        self.tv2.tag_configure("none", foreground="#808080")
        self.tv2.bind("<Double-1>", lambda e: self.on_day_dblclick())

        # --- 車両履歴
        f4 = ttk.Frame(nb)
        nb.add(f4, text=tl("車両履歴"))
        bar = ttk.Frame(f4)
        bar.pack(fill="x", pady=4)
        ttk.Label(bar, text=tl("車両")).pack(side="left", padx=(4, 2))
        self.var_emu = tk.StringVar()
        e2 = ttk.Entry(bar, textvariable=self.var_emu, width=16)
        e2.pack(side="left")
        e2.bind("<Return>", lambda e: self.on_vehicle())
        self.btn_veh = ttk.Button(bar, text=tl("履歴を取得"), command=self.on_vehicle)
        self.btn_veh.pack(side="left", padx=4)
        self.btn_veh_save = ttk.Button(bar, text=tl("この車両の記録を保存"), command=self.on_vehicle_save, state="disabled")
        self.btn_veh_save.pack(side="left")
        ttk.Button(bar, text=tl("ノート…"), command=lambda: self._note_open("vehicle", core.emu_label(self.var_emu.get()))).pack(side="left", padx=4)
        ttk.Button(bar, text=tl("車両DB…"), command=lambda: self._vehicle_open(core.emu_label(self.var_emu.get()))).pack(side="left")
        ttk.Label(bar, text=tl("例: CRH1A-1015 / ダブルクリック: 運用を表示・未保存なら検索")).pack(side="left", padx=10)
        body4 = ttk.Frame(f4)
        body4.pack(fill="both", expand=True)
        self.tv4 = self._tree(body4, ("day", "label", "state", "cnt", "first", "last", "seq"), [
            ("day", tl("運用日"), 90, "center"), ("label", tl("運用"), 90, "center"), ("state", tl("状態"), 100, "w"),
            ("cnt", tl("本数"), 50, "center"), ("first", tl("最初"), 60, "center"), ("last", tl("最後"), 60, "center"),
            ("seq", tl("列車の並び"), 620, "w")], selectmode="browse")
        self.tv4.tag_configure("unknown", foreground="#B45F06")
        self.tv4.tag_configure("none", foreground="#808080")
        self.tv4.bind("<Double-1>", lambda e: self.on_veh_dblclick())

        # --- 保存済み
        f3 = ttk.Frame(nb)
        nb.add(f3, text=tl("保存済み"))
        bar3 = ttk.Frame(f3)
        bar3.pack(side="bottom", fill="x", pady=4)
        ttk.Button(bar3, text=tl("開く"), command=self.on_open_saved).pack(side="left", padx=4)
        ttk.Button(bar3, text=tl("削除"), command=self.on_delete_saved).pack(side="left")
        ttk.Button(bar3, text=tl("ノート・連携…"), command=self.on_saved_note).pack(side="left", padx=10)
        self.var_dfilter = tk.StringVar(value=DEPOT_ALL)             # 所属での絞り込み(保存済み・本日の充当で共通)
        top3 = ttk.Frame(f3)
        top3.pack(side="top", fill="x", pady=(4, 2))
        self.var_dinclude = tk.BooleanVar(value=True)               # その所属の車両が1両でも入る運用も含める
        self._dvalues, self._dtimer = [DEPOT_ALL], None
        ttk.Label(top3, text=tl("所属で絞り込み")).pack(side="left", padx=(4, 4))
        self.cb_dfilter = ttk.Combobox(top3, textvariable=self.var_dfilter, width=26, values=[DEPOT_ALL])   # 選ぶほか、文字を入れて部分一致でも絞れる
        self.cb_dfilter.pack(side="left")
        self._bind_dfilter(self.cb_dfilter)
        ttk.Checkbutton(top3, text=tl("その所属の車両が1両でも入る運用を含める"), variable=self.var_dinclude,
                        command=self._on_dfilter).pack(side="left", padx=8)
        self.lbl_dcount = ttk.Label(top3, text="")
        self.lbl_dcount.pack(side="left", padx=4)
        self.tv3 = self._tree(f3, ("name", "cnt", "m", "upd", "link", "seq", "depot", "mix"), [
            ("name", tl("運用"), 130, "w"), ("cnt", tl("本数"), 55, "center"), ("m", tl("日数"), 45, "center"),
            ("upd", tl("更新"), 120, "center"), ("link", tl("入庫・翌日・ノート(手動で決めたもの)"), 260, "w"),
            ("seq", tl("列車"), 360, "w"), ("depot", tl("所属(原則)"), 270, "w"), ("mix", tl("入る車両の所属(内訳)"), 320, "w")], selectmode="browse")
        self.tv3.configure(displaycolumns=("name", "depot", "mix", "cnt", "m", "upd", "link", "seq"))
        self.tv3.bind("<Double-1>", lambda e: self.on_open_saved())

        # --- 列車一覧
        f13 = self.f13 = ttk.Frame(nb)
        nb.add(f13, text=tl("列車一覧"))
        self._tl_dirty, self._tl_dg, self._tl_timer = True, {}, None
        self.var_tq, self.var_tsvc, self.var_tscope = tk.StringVar(), tk.StringVar(value=tl("すべて")), tk.StringVar(value=TL_DG)
        top13 = ttk.Frame(f13)
        top13.pack(side="top", fill="x", pady=(4, 2))
        ttk.Label(top13, text=tl("列車・運用")).pack(side="left", padx=(4, 2))
        e13 = ttk.Entry(top13, textvariable=self.var_tq, width=10)
        e13.pack(side="left")
        e13.bind("<KeyRelease>", lambda e: self._on_tl_later())
        ttk.Label(top13, text=tl("種別")).pack(side="left", padx=(8, 2))
        self.cb_tsvc = ttk.Combobox(top13, textvariable=self.var_tsvc, state="readonly", width=5, values=[tl("すべて")])
        self.cb_tsvc.pack(side="left")
        ttk.Label(top13, text=tl("範囲")).pack(side="left", padx=(8, 2))
        cb_ts = ttk.Combobox(top13, textvariable=self.var_tscope, state="readonly", width=26, values=[TL_DG, TL_ALL])
        cb_ts.pack(side="left")
        ttk.Label(top13, text=tl("所属")).pack(side="left", padx=(8, 2))
        self.cb_dfilter13 = ttk.Combobox(top13, textvariable=self.var_dfilter, width=20, values=[DEPOT_ALL])
        self.cb_dfilter13.pack(side="left")
        self._bind_dfilter(self.cb_dfilter13)
        ttk.Checkbutton(top13, text=tl("1両でも入る列車を含める"), variable=self.var_dinclude, command=self._on_dfilter).pack(side="left", padx=6)
        self.lbl_tcount = ttk.Label(top13, text="")
        self.lbl_tcount.pack(side="left", padx=4)
        for cb in (self.cb_tsvc, cb_ts):
            cb.bind("<<ComboboxSelected>>", lambda e: self._refresh_trains())
        self.tv13 = self._tree(f13, ("train", "svc", "dg", "from", "dep", "to", "arr", "depot", "last", "chk"), [
            ("train", tl("列車"), 70, "center"), ("svc", tl("種別"), 90, "w"), ("dg", tl("運用(保存済み)"), 130, "center"),
            ("from", tl("発駅"), 130, "w"), ("dep", tl("発"), 55, "center"), ("to", tl("着駅"), 130, "w"), ("arr", tl("着"), 55, "center"),
            ("depot", tl("所属(原則)"), 270, "w"), ("last", tl("最近の充当"), 190, "w"), ("chk", tl("照合"), 100, "w")], selectmode="browse")
        self.tv13.bind("<Double-1>", lambda e: self.on_train_dblclick())

        # --- 発車表(表示)
        f6 = self.f6 = ttk.Frame(nb)
        nb.add(f6, text=tl("発車表"))
        bar6 = ttk.Frame(f6)
        bar6.pack(fill="x", pady=(4, 0))
        self.var_vst, self.var_vdir = tk.StringVar(), tk.StringVar(value=tl("すべて"))
        self.var_vsvc, self.var_vq, self.var_vtime = tk.StringVar(value=tl("すべて")), tk.StringVar(), tk.StringVar()
        self.var_vchk = tk.StringVar(value=tl("すべて"))
        self.var_vline = tk.StringVar(value=tl("(すべて)"))
        ttk.Label(bar6, text=tl("路線")).pack(side="left", padx=(4, 2))
        self.cb_vline = ttk.Combobox(bar6, textvariable=self.var_vline, state="readonly", width=14, values=[tl("(すべて)")])
        self.cb_vline.pack(side="left")
        self.cb_vline.bind("<<ComboboxSelected>>", lambda e: self._refresh_view_stations())
        ttk.Label(bar6, text=tl("駅")).pack(side="left", padx=(10, 2))
        self.cb_vst = ttk.Combobox(bar6, textvariable=self.var_vst, state="readonly", width=10)
        self.cb_vst.pack(side="left")
        ttk.Label(bar6, text=tl("発着")).pack(side="left", padx=(10, 2))
        cb_dir = ttk.Combobox(bar6, textvariable=self.var_vdir, state="readonly", width=9,
                              values=[tl("すべて"), tl("発"), tl("着"), tl("当駅始発"), tl("当駅終着"), tl("途中停車")])
        cb_dir.pack(side="left")
        ttk.Label(bar6, text=tl("種別")).pack(side="left", padx=(10, 2))
        self.cb_vsvc = ttk.Combobox(bar6, textvariable=self.var_vsvc, state="readonly", width=6, values=[tl("すべて")])
        self.cb_vsvc.pack(side="left")
        ttk.Label(bar6, text=tl("照合")).pack(side="left", padx=(10, 2))
        cb_chk = ttk.Combobox(bar6, textvariable=self.var_vchk, state="readonly", width=8,
                              values=[tl("すべて"), tl("未照合"), tl("照合済"), tl("記録なし")])
        cb_chk.pack(side="left")
        ttk.Label(bar6, text=tl("時刻から")).pack(side="left", padx=(10, 2))
        e_t = ttk.Entry(bar6, textvariable=self.var_vtime, width=6)
        e_t.pack(side="left")
        ttk.Label(bar6, text=tl("検索")).pack(side="left", padx=(10, 2))
        e_q = ttk.Entry(bar6, textvariable=self.var_vq, width=14)
        e_q.pack(side="left")
        for cb in (self.cb_vst, cb_dir, self.cb_vsvc, cb_chk):
            cb.bind("<<ComboboxSelected>>", lambda e: self._refresh_view())
        for en in (e_t, e_q):
            en.bind("<KeyRelease>", lambda e: self._refresh_view())
        bar6b = ttk.Frame(f6)
        bar6b.pack(fill="x", pady=(2, 4))
        self.btn_batch = ttk.Button(bar6b, text=tl("表示中の列車を一括照合(自動保存)"), command=self.on_batch)
        self.btn_batch.pack(side="left", padx=4)
        self.btn_cancel = ttk.Button(bar6b, text=tl("中止"), command=self.on_cancel, state="disabled")
        self.btn_cancel.pack(side="left")
        ttk.Button(bar6b, text=tl("路線から選択…"), command=self.open_line_dialog).pack(side="left", padx=(10, 0))
        self.var_skip = tk.BooleanVar(value=True)
        ttk.Checkbutton(bar6b, text=tl("照合済み・記録なしは飛ばす"), variable=self.var_skip).pack(side="left", padx=10)
        self.lbl_vcount = ttk.Label(bar6b, text="")
        self.lbl_vcount.pack(side="left", padx=10)
        pane = ttk.PanedWindow(f6, orient="vertical")
        pane.pack(fill="both", expand=True)
        top6 = ttk.Frame(pane)
        pane.add(top6, weight=3)
        self.tv6 = self._tree(top6, ("arr", "dep", "train", "svc", "from", "to", "role", "dg", "chk", "today", "depot"), [
            ("arr", tl("着"), 110, "center"), ("dep", tl("発"), 110, "center"), ("train", tl("列車番号"), 80, "center"),
            ("svc", tl("種別"), 130, "center"), ("from", tl("始発"), 120, "center"), ("to", tl("終着"), 120, "center"),
            ("role", tl("区分"), 130, "center"), ("dg", tl("運用(保存済み)"), 130, "center"), ("chk", tl("照合"), 110, "w"),
            ("today", tl("本日の充当"), 190, "w"), ("depot", tl("所属(原則)"), 190, "w")], selectmode="browse")
        self.tv6.tag_configure("bad", background="#F4CCCC")
        self.tv6.tag_configure("part", background="#FFF2CC")
        self.tv6.bind("<<TreeviewSelect>>", lambda e: self._on_view_select())
        self.tv6.bind("<Double-1>", lambda e: self.on_view_dblclick())
        bot6 = ttk.Frame(pane)
        pane.add(bot6, weight=2)
        head6 = ttk.Frame(bot6)
        head6.pack(fill="x", pady=2)
        self.lbl_detail = ttk.Label(head6, text=tl("列車を選ぶと、停車駅と運用が出ます(ダブルクリックで運用を検索)。"),
                                    font=("", 10, "bold"), wraplength=1080, justify="left")
        self.lbl_detail.pack(side="top", anchor="w", padx=4)
        brow = ttk.Frame(head6)
        brow.pack(side="top", anchor="w", padx=2, pady=2)
        ttk.Button(brow, text=tl("この列車の運用を検索"), command=self.on_view_dblclick).pack(side="left", padx=2)
        ttk.Button(brow, text=tl("充当履歴を取得"), command=self.on_train_history).pack(side="left", padx=2)
        ttk.Button(brow, text=tl("停車駅を再取得"), command=self.on_route_refresh).pack(side="left", padx=2)
        ttk.Button(brow, text=tl("経由路線を推測"), command=self.on_infer_lines).pack(side="left", padx=2)
        ttk.Button(brow, text=tl("ノート…"), command=lambda: self._note_open("train", self.cur_train or "")).pack(side="left", padx=2)
        self.lbl_lines = ttk.Label(head6, text="", wraplength=1080, justify="left", foreground="#1a5fb4")
        self.lbl_lines.pack(side="top", anchor="w", padx=4)
        mid6 = ttk.Frame(bot6)
        mid6.pack(fill="both", expand=True)
        lf = ttk.Frame(mid6)
        lf.pack(side="left", fill="both", expand=True)
        self.tv7 = self._tree(lf, ("no", "station", "arr", "dep", "stay", "travel", "role"), [
            ("no", "#", 30, "e"), ("station", tl("停車駅"), 170, "w"), ("arr", tl("着"), 80, "center"), ("dep", tl("発"), 80, "center"),
            ("stay", tl("停車"), 55, "center"), ("travel", tl("所要"), 60, "center"), ("role", "", 50, "center")])
        rf = ttk.Frame(mid6)
        rf.pack(side="left", fill="y", padx=(8, 0))
        self.tv8 = self._tree(rf, ("day", "emu"), [("day", tl("充当(新しい順)"), 110, "center"), ("emu", tl("車両"), 110, "center")])

        # --- 本日の充当
        f9 = ttk.Frame(nb)
        nb.add(f9, text=tl("本日の充当"))
        bar9 = ttk.Frame(f9)
        bar9.pack(fill="x", pady=4)
        self.btn_today = ttk.Button(bar9, text=tl("本日の充当を更新(保存済みの全運用)"), command=self.on_today_refresh)
        self.btn_today.pack(side="left", padx=4)
        self.btn_cancel2 = ttk.Button(bar9, text=tl("中止"), command=self.on_cancel, state="disabled")
        self.btn_cancel2.pack(side="left")
        ttk.Label(bar9, text=tl("所属")).pack(side="left", padx=(10, 4))
        self.cb_dfilter9 = ttk.Combobox(bar9, textvariable=self.var_dfilter, width=22, values=[DEPOT_ALL])
        self.cb_dfilter9.pack(side="left")
        self._bind_dfilter(self.cb_dfilter9)
        self.lbl_today = ttk.Label(bar9, text=tl("運用に今日すでに充当記録のある列車があれば、同じ運用の他の列車の車両を推定します。"))
        self.lbl_today.pack(side="left", padx=10)
        pan9 = ttk.PanedWindow(f9, orient="vertical")
        pan9.pack(fill="both", expand=True)
        top9 = ttk.Frame(pan9)
        pan9.add(top9, weight=3)
        self.tv9 = self._tree(top9, ("name", "emu", "state", "done", "evi", "next", "stable", "nxt", "depot", "cand"), [
            ("name", tl("運用"), 120, "w"), ("emu", tl("車両(今日)[所属]"), 250, "center"), ("state", tl("状態"), 75, "center"),
            ("done", tl("走行済み"), 60, "center"), ("evi", tl("根拠(記録のある列車)"), 200, "w"), ("next", tl("次の列車"), 100, "center"),
            ("stable", tl("入庫駅"), 90, "center"), ("nxt", tl("翌日の運用"), 130, "center"), ("depot", tl("所属(原則)"), 230, "w"),
            ("cand", tl("候補(今日まだ記録のない運用)"), 260, "w")], selectmode="browse")
        self.tv9.tag_configure("bad", background="#F4CCCC")
        self.tv9.tag_configure("none", foreground="#808080")
        self.tv9.bind("<Double-1>", lambda e: self.on_today_dblclick())
        bot9 = ttk.Frame(pan9)
        pan9.add(bot9, weight=1)
        ttk.Label(bot9, text=tl("明日の充当(予想): 今日の運用の車両が、日をまたぐ連携で明日入る運用"), font=("", 10, "bold")).pack(anchor="w", padx=4)
        fr9 = ttk.Frame(bot9)
        fr9.pack(fill="both", expand=True)
        self.tv9b = self._tree(fr9, ("name", "emu", "src"), [
            ("name", tl("明日の運用"), 130, "w"), ("emu", tl("車両(予想)"), 130, "center"), ("src", tl("もとの運用(今日)"), 300, "w")])
        self.tv9b.tag_configure("bad", background="#F4CCCC")

        # --- ノート・連携
        f10 = ttk.Frame(nb)
        self.f10 = f10
        nb.add(f10, text=tl("ノート・連携"))
        pan10 = ttk.PanedWindow(f10, orient="horizontal")
        pan10.pack(fill="both", expand=True)
        left10 = ttk.Frame(pan10)
        pan10.add(left10, weight=3)
        self.tv10 = self._tree(left10, ("kind", "target", "start", "stable", "nxt", "note"), [
            ("kind", tl("種類"), 45, "center"), ("target", tl("対象"), 90, "w"), ("start", tl("出庫駅"), 65, "center"),
            ("stable", tl("入庫駅"), 65, "center"), ("nxt", tl("翌日の運用"), 120, "center"), ("note", tl("ノート"), 220, "w")],
            selectmode="browse")
        self.tv10.bind("<<TreeviewSelect>>", lambda e: self._note_pick())
        right10 = ttk.Frame(pan10, padding=8)
        pan10.add(right10, weight=2)
        self._note_target = None
        self._note_busy = False
        self._nd = {}
        self.lbl_nt = ttk.Label(right10, text=tl("左の一覧から選ぶか、下で対象を指定して「開く」を押してください。"), font=("", 10, "bold"), wraplength=330)
        self.lbl_nt.pack(anchor="w")
        sel10 = ttk.Frame(right10)
        sel10.pack(fill="x", pady=6)
        self.cb_nkind = ttk.Combobox(sel10, values=[tl("運用"), tl("列車"), tl("車両")], state="readonly", width=6)
        self.cb_nkind.set(tl("運用"))
        self.cb_nkind.pack(side="left")
        self.var_nid = tk.StringVar()
        ttk.Entry(sel10, textvariable=self.var_nid, width=22).pack(side="left", padx=4)
        ttk.Button(sel10, text=tl("開く"), command=self._note_open_typed).pack(side="left")
        self.fr_link = ttk.LabelFrame(right10, text=tl("日をまたぐ連携(運用)"), padding=6)
        self.fr_link.pack(fill="x", pady=4)
        self.var_nstable, self.var_nnext = tk.StringVar(), tk.StringVar()
        ttk.Label(self.fr_link, text=tl("入庫駅")).grid(row=0, column=0, sticky="w")
        ttk.Entry(self.fr_link, textvariable=self.var_nstable, width=18).grid(row=0, column=1, sticky="w", padx=4)
        self.lbl_nauto = ttk.Label(self.fr_link, text="", foreground="#555555")
        self.lbl_nauto.grid(row=0, column=2, sticky="w")
        ttk.Label(self.fr_link, text=tl("翌日の運用")).grid(row=1, column=0, sticky="w", pady=4)
        self.cb_nnext = ttk.Combobox(self.fr_link, textvariable=self.var_nnext, width=18)
        self.cb_nnext.grid(row=1, column=1, columnspan=2, sticky="w", padx=4)
        self.lbl_nstats = ttk.Label(self.fr_link, text="", wraplength=330, justify="left", foreground="#1a5fb4")
        self.lbl_nstats.grid(row=2, column=0, columnspan=3, sticky="w")
        ttk.Label(right10, text=tl("ノート")).pack(anchor="w", pady=(8, 0))
        self.txt_note = tk.Text(right10, height=9, width=36, wrap="word", font=("", 10))
        self.txt_note.pack(fill="both", expand=True)
        bar10 = ttk.Frame(right10)
        bar10.pack(fill="x", pady=6)
        ttk.Button(bar10, text=tl("保存"), command=self._note_save).pack(side="left")
        ttk.Button(bar10, text=tl("ノートと連携を消す"), command=self._note_clear).pack(side="left", padx=6)

        # --- 車両DB
        f11 = ttk.Frame(nb)
        self.f11 = f11
        nb.add(f11, text=tl("車両DB"))
        self.nb_vdb = ttk.Notebook(f11)
        self.nb_vdb.pack(fill="both", expand=True)
        pv = ttk.Frame(self.nb_vdb)
        self.nb_vdb.add(pv, text=tl("車両"))
        pr = ttk.Frame(self.nb_vdb)
        self.nb_vdb.add(pr, text=tl("運用・列車の所属(原則)"))
        bar11 = ttk.Frame(pv)
        bar11.pack(fill="x", pady=4)
        self.var_fdepot, self.var_fmodel, self.var_fq = tk.StringVar(value=tl("すべて")), tk.StringVar(value=tl("すべて")), tk.StringVar()
        ttk.Label(bar11, text=tl("所属")).pack(side="left", padx=(4, 2))
        self.cb_fdepot = ttk.Combobox(bar11, textvariable=self.var_fdepot, state="readonly", width=16, values=[tl("すべて"), tl("(未登録)")])
        self.cb_fdepot.pack(side="left")
        ttk.Label(bar11, text=tl("形式")).pack(side="left", padx=(8, 2))
        self.cb_fmodel = ttk.Combobox(bar11, textvariable=self.var_fmodel, state="readonly", width=12, values=[tl("すべて")])
        self.cb_fmodel.pack(side="left")
        ttk.Label(bar11, text=tl("検索")).pack(side="left", padx=(8, 2))
        e_fq = ttk.Entry(bar11, textvariable=self.var_fq, width=14)
        e_fq.pack(side="left")
        for cb in (self.cb_fdepot, self.cb_fmodel):
            cb.bind("<<ComboboxSelected>>", lambda e: self._refresh_vdb())
        e_fq.bind("<KeyRelease>", lambda e: self._refresh_vdb())
        for t, cmd in [(tl("まとめて登録…"), self._vdb_bulk), (tl("サイトから取得…"), self._vdb_site), (tl("CSV読込…"), self._vdb_csv_import), (tl("CSV書出…"), self._vdb_csv_export),
                       (tl("一覧を更新"), self._refresh_vdb)]:
            ttk.Button(bar11, text=t, command=cmd).pack(side="left", padx=3)
        self.lbl_fcount = ttk.Label(bar11, text="")
        self.lbl_fcount.pack(side="left", padx=8)
        pan11 = ttk.PanedWindow(pv, orient="horizontal")
        pan11.pack(fill="both", expand=True)
        left11 = ttk.Frame(pan11)
        pan11.add(left11, weight=3)
        self.tv11 = self._tree(left11, ("emu", "model", "depot", "bureau", "cars", "days", "top", "note"), [
            ("emu", tl("車両"), 140, "w"), ("model", tl("形式"), 90, "w"), ("depot", tl("所属"), 110, "w"), ("bureau", tl("路局"), 90, "w"),
            ("cars", tl("両数"), 40, "center"), ("days", tl("実績(日)"), 55, "center"), ("top", tl("よく入る運用"), 110, "w"),
            ("note", tl("備考"), 120, "w")], selectmode="browse")
        self.tv11.tag_configure("none", foreground="#808080")
        self.tv11.bind("<<TreeviewSelect>>", lambda e: self._vdb_pick())
        right11 = ttk.Frame(pan11, padding=8)
        pan11.add(right11, weight=2)
        self.lbl_vsel = ttk.Label(right11, text=tl("左の一覧から車両を選んでください。"), font=("", 10, "bold"), wraplength=330)
        self.lbl_vsel.pack(anchor="w")
        grid11 = ttk.Frame(right11)
        grid11.pack(fill="x", pady=6)
        self.var_emodel, self.var_edepot, self.var_ebureau = tk.StringVar(), tk.StringVar(), tk.StringVar()
        self.var_ecars, self.var_esince, self.var_etags = tk.StringVar(), tk.StringVar(), tk.StringVar()
        ttk.Label(grid11, text=tl("形式")).grid(row=0, column=0, sticky="w", pady=2)
        ttk.Entry(grid11, textvariable=self.var_emodel, width=22).grid(row=0, column=1, sticky="w", padx=6)
        ttk.Label(grid11, text=tl("所属(動車所)")).grid(row=1, column=0, sticky="w", pady=2)
        self.cb_edepot = ttk.Combobox(grid11, textvariable=self.var_edepot, width=20)
        self.cb_edepot.grid(row=1, column=1, sticky="w", padx=6)
        for i, (lab, var) in enumerate([(tl("路局"), self.var_ebureau), (tl("両数"), self.var_ecars), (tl("配属日"), self.var_esince),
                                        (tl("タグ"), self.var_etags)], 2):
            ttk.Label(grid11, text=lab).grid(row=i, column=0, sticky="w", pady=2)
            ttk.Entry(grid11, textvariable=var, width=22).grid(row=i, column=1, sticky="w", padx=6)
        ttk.Label(right11, text=tl("備考")).pack(anchor="w")
        self.txt_enote = tk.Text(right11, height=5, width=34, wrap="word", font=("", 10))
        self.txt_enote.pack(fill="x")
        bar11b = ttk.Frame(right11)
        bar11b.pack(fill="x", pady=6)
        ttk.Button(bar11b, text=tl("保存"), command=self._vdb_save).pack(side="left")
        ttk.Button(bar11b, text=tl("DBから消す"), command=self._vdb_delete).pack(side="left", padx=6)
        ttk.Button(bar11b, text=tl("この車両の履歴"), command=lambda: self._vdb_history()).pack(side="left")
        self.lbl_vuse = ttk.Label(right11, text="", wraplength=330, justify="left", foreground="#1a5fb4")
        self.lbl_vuse.pack(anchor="w", pady=4)
        # -- 運用・列車の所属(原則)のページ
        top12 = ttk.LabelFrame(pr, text=tl("手動の規則(原則 この所属の車両で走る)。実績より優先します"), padding=6)
        top12.pack(fill="x", padx=6, pady=6)
        self.cb_rkind = ttk.Combobox(top12, values=[tl("列車"), tl("運用")], state="readonly", width=6)
        self.cb_rkind.set(tl("列車"))
        self.cb_rkind.pack(side="left")
        self.var_rtarget, self.var_rdepot, self.var_rnote = tk.StringVar(), tk.StringVar(), tk.StringVar()
        ttk.Entry(top12, textvariable=self.var_rtarget, width=12).pack(side="left", padx=4)
        ttk.Label(top12, text=tl("→ 所属")).pack(side="left")
        self.cb_rdepot = ttk.Combobox(top12, textvariable=self.var_rdepot, width=18)
        self.cb_rdepot.pack(side="left", padx=4)
        ttk.Label(top12, text=tl("メモ")).pack(side="left")
        ttk.Entry(top12, textvariable=self.var_rnote, width=26).pack(side="left", padx=4)
        ttk.Button(top12, text=tl("追加・更新"), command=self._vrule_save).pack(side="left", padx=4)
        ttk.Button(top12, text=tl("この規則を消す"), command=self._vrule_delete).pack(side="left")
        look12 = ttk.Frame(pr)
        look12.pack(fill="x", padx=6)
        ttk.Label(look12, text=tl("列車の所属を調べる")).pack(side="left")
        self.var_rlook = tk.StringVar()
        e_look = ttk.Entry(look12, textvariable=self.var_rlook, width=12)
        e_look.pack(side="left", padx=4)
        e_look.bind("<Return>", lambda e: self._vlookup_train())
        ttk.Button(look12, text=tl("調べる"), command=self._vlookup_train).pack(side="left")
        self.lbl_rlook = ttk.Label(look12, text="", wraplength=900, justify="left", foreground="#1a5fb4")
        self.lbl_rlook.pack(side="left", padx=10)
        body12 = ttk.Frame(pr)
        body12.pack(fill="both", expand=True, pady=6)
        self.tv12 = self._tree(body12, ("kind", "target", "depot", "source", "share", "counts", "note"), [
            ("kind", tl("種類"), 50, "center"), ("target", tl("対象"), 100, "w"), ("depot", tl("所属(原則)"), 140, "w"),
            ("source", tl("根拠"), 50, "center"), ("share", tl("実績"), 80, "center"), ("counts", tl("充当した車両の所属の内訳"), 380, "w"),
            ("note", tl("メモ"), 200, "w")], selectmode="browse")
        self.tv12.tag_configure("rule", background="#E2EFDA")
        self.tv12.bind("<<TreeviewSelect>>", lambda e: self._vrule_pick())
        nb.bind("<<NotebookTabChanged>>", self._on_tab_changed)

        # --- 駅の設定
        f5 = ttk.Frame(nb)
        nb.add(f5, text=tl("駅の設定"))
        bar5 = ttk.Frame(f5)
        bar5.pack(side="bottom", fill="x", pady=4)
        for t, cmd in [(tl("選択した駅を取得/更新"), self.on_board_fetch), (tl("使用 ON/OFF"), self.on_board_toggle),
                       (tl("路線から駅を選ぶ…"), self.open_line_dialog), (tl("駅名で検索して追加…"), self.on_board_search),
                       (tl("駅IDまたはURLで追加…"), self.on_board_add),
                       (tl("取得済みを削除"), self.on_board_remove)]:
            ttk.Button(bar5, text=t, command=cmd).pack(side="left", padx=4)
        ttk.Label(bar5, text=tl("駅は取得した発車表の行先から増えます")).pack(side="left", padx=8)
        self.tv5 = self._tree(f5, ("use", "name", "state", "cnt", "upd", "kid"), [
            ("use", tl("使用"), 50, "center"), ("name", tl("駅名"), 150, "w"), ("state", tl("状態"), 90, "center"),
            ("cnt", tl("本数"), 60, "center"), ("upd", tl("更新"), 90, "center"), ("kid", tl("駅ID"), 300, "w")], selectmode="extended")
        self.tv5.tag_configure("unloaded", foreground="#808080")

        bottom = ttk.Frame(self, padding=8)
        bottom.pack(fill="x")
        self.btn_save = ttk.Button(bottom, text=tl("この運用を保存"), command=self.on_save, state="disabled")
        self.btn_save.pack(side="left")
        self.btn_excel = ttk.Button(bottom, text=tl("Excelに出力…"), command=self.on_export)       # 出力中は、「中止」になる
        self.btn_excel.pack(side="left", padx=8)
        ttk.Button(bottom, text=tl("取得間隔・保存データ…"), command=self.open_settings).pack(side="left")
        self.pb = ttk.Progressbar(bottom, mode="indeterminate", length=120)
        self.pb.pack(side="right")
        self.lbl_net = ttk.Label(bottom, text="", foreground="#555555")
        self.lbl_net.pack(side="right", padx=10)
        status = ttk.Frame(self, padding=(10, 0, 10, 6))
        status.pack(fill="x")
        self.lbl_status = ttk.Label(status, text="", wraplength=1100, justify="left")
        self.lbl_status.pack(fill="x")

    # ------------------------------------------------------------ 状態・スレッド
    def _update_status(self, s):
        self.lbl_status.config(text=s)

    def _run(self, fn, done, on_error=None, cancellable=False):
        if self.busy:
            return
        self.busy = True
        for b in (self.btn_search, self.btn_board, self.btn_veh, self.btn_batch, self.btn_today):
            b.config(state="disabled")
        for b in (self.btn_cancel, self.btn_cancel2):
            b.config(state="normal" if cancellable else "disabled")
        self.pb.start(12)

        def work():
            try:
                self.q.put(("done", fn(), done))
            except Exception as e:  # noqa: BLE001
                self.q.put(("err", e, on_error))

        threading.Thread(target=work, daemon=True).start()

    def _poll(self):
        txt = core.NET.text()
        if txt != self._net_txt:
            self._net_txt = txt
            self.lbl_net.config(text=txt)
        try:
            while True:
                kind, a, b = self.q.get_nowait()
                if kind == "msg":
                    self._update_status(a)
                    continue
                if kind == "route":                      # 停車駅(route)の取得結果(画面の操作とは別に届く)
                    self._route_pending.discard(a)
                    if a == self.cur_train:
                        self._route_failed(a, b) if isinstance(b, Exception) else self._fill_route(b)
                    continue
                if kind == "today":                      # 本日の充当(列車を選んだときの背景取得)
                    self._today_pending.discard(a)
                    if not isinstance(b, Exception):
                        self.today_cache[a] = b
                        self._refresh_today_column()
                        self._refresh_today_tab()
                        self._update_detail()
                    continue
                self.busy = False
                self.pb.stop()
                for w in (self.btn_search, self.btn_board, self.btn_veh, self.btn_batch, self.btn_today):
                    w.config(state="normal")
                for w in (self.btn_cancel, self.btn_cancel2):
                    w.config(state="disabled")
                if kind == "err":
                    if b:
                        b(a)
                    else:
                        self._update_status(tl("エラー"))
                        messagebox.showerror(tl("エラー"), str(a))
                else:
                    b(a)
                if self._view_dirty:
                    self._view_dirty = False
                    self._refresh_view()
        except queue.Empty:
            pass
        self._poll_id = self.after(100, self._poll)

    # ------------------------------------------------------------ 検索
    def on_search(self):
        no = self.var_train.get().strip().upper()
        if not no:
            return
        self.var_train.set(no)
        if self.var_offline.get():
            d = self.store.find_by_train(no)
            if d:
                self._show_saved(d, tl("保存済みから表示しました(最新を取得するには「保存済みを優先」を外して検索)"))
                return
        ci = self.store.check_info(no)
        if ci and ci.get("status") in ("novehicle", "notrain"):
            detail = "\n".join((ci.get("detail") or [])[:5])
            if not messagebox.askyesno(tl("再取得の確認"), tl("{no} は {0} に照合済みで、結果は「{1}」でした。\n{detail}\n\nもう一度取得しますか?", ci.get('at', ''), core.check_text(ci), no=no, detail=detail)):
                self._update_status(tl("{no}: {0}(取得しませんでした)", core.check_text(ci), no=no))
                return
        try:
            days = max(1, min(30, int(self.var_days.get())))
        except (tk.TclError, ValueError):
            days = 10
        self._update_status(tl("取得中…"))
        self._run(lambda: core.build_diagram(self.api, no, days, self.boards,
                                             progress=lambda s: self.q.put(("msg", s, None))),
                  self._show_result, on_error=lambda e: self._search_failed(e, no))

    def _search_failed(self, exc, no):
        self._update_status(tl("エラー"))
        if isinstance(exc, (core.NoVehicleRecord, core.NotFound)) and self.store.record_failure(no, exc):
            self._refresh_view()
            detail = "\n".join((getattr(exc, "detail", None) or [str(exc)])[:5])
            messagebox.showinfo(tl("照合結果"), tl("{no}: {0}\n{detail}\n\n発車表の「照合」列に記録しました。次に取得するときは、先に確認が出ます。", core.check_text(self.store.check_info(no)), no=no, detail=detail))
        else:
            messagebox.showerror(tl("エラー"), str(exc))

    def _show_result(self, res):
        self.result = res
        self._fill_legs(res["legs"], res["m"])
        self.tv2.delete(*self.tv2.get_children())
        for d in sorted(res["days"], key=lambda x: x["day"], reverse=True):
            memo = tl("・").join(x for x, f in [(tl("取得範囲の端"), d["edge"]), (tl("進行中"), d["progress"])] if f)
            if d["match"] < 0.8 and not memo:
                memo = tl("一部のみ記録")
            self.tv2.insert("", "end", values=(d["day"], d["emu"], f"{int(d['match'] * 100)}%", memo,
                                               len(d["trains"]), " → ".join(d["trains"])),
                            tags=("partial",) if d["partial"] else ())
        for sd in res.get("skipped_detail", []):
            self.tv2.insert("", "end", values=(sd["day"], sd["emu"], "", sd["reason"], 0, tl("(この日は使えませんでした)")),
                            tags=("none",))
        gaps = sum(1 for l in res["legs"] if l["kind"] == "gap")
        ests = sum(1 for l in res["legs"] if l["kind"] == "est")
        sk = tl(" / 使えなかった日 {0}(車両履歴の範囲外など)", len(res['skipped'])) if res["skipped"] else ""
        self.lbl_summary.config(text=tl("{0}  ―  {1}本 / {2}日分  (推定 {ests}・欠落? {gaps}){sk}", res['name'], len(res['legs']) - gaps, res['m'], ests=ests, gaps=gaps, sk=sk))
        self.btn_save.config(state="normal")
        self.nb.select(0)
        self._update_status(tl("検索しました。内容を確認して「この運用を保存」を押してください。"))

    def _fill_legs(self, legs, m):
        self.tv.delete(*self.tv.get_children())
        i = 0
        for lg in legs:
            if lg["kind"] == "gap":
                self.tv.insert("", "end", values=("", tl("(欠落?)"), lg.get("from", ""), "", lg.get("to", ""), "", "",
                                                  tl("前の列車の着駅と次の列車の発駅が違います")), tags=("gap",))
                continue
            i += 1
            state = tl("推定(1日だけ)") if lg["kind"] == "est" else ""
            if lg.get("arr") and lg["arr"] != lg["rec"]:
                state = (state + " " if state else "") + tl("時刻表の着 {0}", lg['arr'])
            self.tv.insert("", "end", values=(i, lg["train"], lg.get("from", ""), lg.get("dep", ""), lg.get("to", ""),
                                              lg["rec"], f"{lg['n']}/{m}", state),
                           tags=(lg["kind"],) if lg["kind"] != "ok" else ())

    # ------------------------------------------------------------ 保存
    def on_save(self):
        if not self.result:
            return
        res = self.result
        rid = None
        sim = self.store.find_similar(res)
        if sim:
            ans = messagebox.askyesnocancel(
                tl("保存"), tl("よく似た運用『{name}』が保存済みです。\n\nはい: 上書き更新する\nいいえ: 別の運用として保存する\nキャンセル: 保存しない", name=core.diagram_name(sim)))
            if ans is None:
                return
            rid = sim if ans else None
        did = self.store.save(res, rid)
        self._refresh_saved()
        self._update_status(tl("保存しました: {name}  (保存済み {0}件)", len(self.store.d['diagrams']), name=core.diagram_name(did)))

    def _depot_index(self):
        if self._dindex is None:
            self._dindex = core.DepotIndex(self.store, core.NET.cache)
        return self._dindex

    def _has_depot_data(self) -> bool:
        return bool(self.store.d["vehicles"] or self.store.d["rules"])

    def _depot_changed(self):
        """車両DB・規則・設定が変わったあと: 索引を作り直し、関係する画面を更新する。"""
        self._dindex = None
        self._vdb_dirty = self._tl_dirty = True
        self._refresh_view()
        self._refresh_today_tab()
        if self.nb.select() == str(self.f13):
            self._refresh_trains()
        if self.nb.select() == str(self.f11):
            self._refresh_vdb()

    def _depot_pass(self, principal: str, others: list) -> bool:
        """所属の絞り込みに合うか。principal は所属(原則)、others は、入る車両の所属(内訳)。
        文字は部分一致(「南京南」で「南京南动车所」にも合う)。「含める」なら、多数派でなくても、その所属の車両が1両でも入れば合う。"""
        f = self.var_dfilter.get().strip()
        if f in ("", DEPOT_ALL):
            return True
        if f == DEPOT_NONE:
            return not principal
        names = [principal] + (list(others) if self.var_dinclude.get() else [])
        return any(f.casefold() in n.casefold() for n in names if n)

    def _depot_ok(self, did, idx) -> bool:
        """所属の絞り込みに合う運用か。idx は所属の索引(車両DB・規則がなければ None)。"""
        j = idx.diagram(did) if idx else None
        return self._depot_pass(j["depot"] if j else "", [d for d, _ in j["counts"]] if j else [])

    def _update_dfilter(self, idx):
        """絞り込みの選択肢を、いまの運用に出てくる所属で作り直す。選択肢から選んでいた所属がなくなったら「すべて」に戻す
        (自分で入れた文字は、そのまま残す)。"""
        with self.store.lock:
            dids = list(self.store.d["diagrams"])
        js = [idx.diagram(did) for did in dids] if idx else []
        names = {j["depot"] for j in js if j["depot"]} | {d for j in js for d, _ in j["counts"]}
        values = [DEPOT_ALL] + sorted(names) + ([DEPOT_NONE] if any(not j["depot"] for j in js) and names else [])
        for cb in (self.cb_dfilter, self.cb_dfilter9, self.cb_dfilter13):
            cb["values"] = values
        if self.var_dfilter.get() in self._dvalues and self.var_dfilter.get() not in values:
            self.var_dfilter.set(DEPOT_ALL)
        self._dvalues = values

    def _bind_dfilter(self, cb):
        cb.bind("<<ComboboxSelected>>", lambda e: self._on_dfilter())
        cb.bind("<Return>", lambda e: self._on_dfilter())
        cb.bind("<KeyRelease>", lambda e: self._on_dfilter_later())

    def _on_dfilter_later(self):
        """文字を入れている間は、少し待ってから絞り込む(1文字ごとに作り直さない)。"""
        if self._dtimer:
            self.after_cancel(self._dtimer)
        self._dtimer = self.after(300, self._on_dfilter)

    def _on_dfilter(self):
        if self._dtimer:
            self.after_cancel(self._dtimer)
            self._dtimer = None
        self._fill_saved(self._depot_index() if self._has_depot_data() else None)
        self._refresh_today_tab()
        self._tl_dirty = True
        if self.nb.select() == str(self.f13):
            self._refresh_trains()

    def _refresh_saved(self):
        self._dindex = None
        self._vdb_dirty = self._tl_dirty = True
        idx = self._depot_index() if self._has_depot_data() else None
        self._update_dfilter(idx)
        self._fill_saved(idx)
        self._refresh_view()                      # 発車表の「運用」列も更新
        self._refresh_notes_tab()

    def _fill_saved(self, idx):
        self.tv3.delete(*self.tv3.get_children())
        shown = total = 0
        with self.store.lock:
            for did, d in sorted(self.store.d["diagrams"].items(), key=lambda kv: core.natural_key(kv[0])):
                total += 1
                if not self._depot_ok(did, idx):
                    continue
                shown += 1
                trains = [l["train"] for l in d["legs"] if l["kind"] != "gap"]
                lk, nt = self.store.d["links"].get(did) or {}, self.store.d["notes"].get(f"diagram:{did}")
                link = " ".join(x for x in (tl("入庫 {0}", lk['stable']) if lk.get("stable") else "",
                                            tl("→ 翌日 {0}", lk['next']) if lk.get("next") else "",
                                            (tl("ノート: ") + nt["text"].replace("\n", " / ")[:30]) if nt else "") if x)
                j = idx.diagram(did) if idx else None
                mix = tl("・").join(f"{dp} {n}" for dp, n in (j["counts"][:4] if j else []))
                self.tv3.insert("", "end", iid=did, values=(d["name"], len(trains), d.get("m", ""), d.get("updated", ""),
                                                            link, " → ".join(trains), core.depot_text(j), mix))
        self.lbl_dcount.config(text=tl("{shown}/{total}運用", shown=shown, total=total) if shown != total else tl("{total}運用", total=total))

    def _selected_saved(self):
        sel = self.tv3.selection()
        return self.store.d["diagrams"].get(sel[0]) if sel else None

    def on_open_saved(self):
        d = self._selected_saved()
        if d:
            self._show_saved(d, tl("保存済みの運用を表示しています。"))

    def _show_saved(self, d, msg):
        self.result = None
        self.btn_save.config(state="disabled")
        legs = core.fill_stations(copy.deepcopy(d["legs"]), self.boards)   # 最新の発着表で駅を埋め、欠落(?)を判定し直す
        self._fill_legs(legs, d.get("m", 0))
        self.tv2.delete(*self.tv2.get_children())
        resolver = self.store.make_resolver()          # 日別の並びが多くても速いよう、索引で照合する
        with self.store.lock:
            for key, ch in sorted(self.store.d["chains"].items(), key=lambda kv: kv[1]["day"], reverse=True):
                label, partial = resolver(ch)
                if label == d["id"]:
                    self.tv2.insert("", "end", values=(ch["day"], ch["emu"], "", tl("一部のみ") if partial else "",
                                                       len(ch["trains"]), " → ".join(ch["trains"])),
                                    tags=("partial",) if partial else ())
        n = sum(1 for l in d["legs"] if l["kind"] != "gap")
        self.lbl_summary.config(text=tl("{0}  ―  {n}本 / {1}日分  (保存: {2})", d['name'], d.get('m', '?'), d.get('updated', ''), n=n))
        self.nb.select(0)
        self._update_status(msg)

    def on_delete_saved(self):
        d = self._selected_saved()
        if d and messagebox.askyesno(tl("削除"), tl("『{0}』を削除しますか?\n(車両×日の記録は残ります)", d['name'])):
            self.store.delete(d["id"])
            self._refresh_saved()

    # ------------------------------------------------------------ 車両履歴
    def on_day_dblclick(self):
        sel = self.tv2.selection()
        if not sel:
            return
        emu = self.tv2.item(sel[0])["values"][1]
        self.var_emu.set(emu)
        self.nb.select(2)
        self.on_vehicle()

    def on_vehicle(self):
        emu = core.emu_label(self.var_emu.get())
        if not emu:
            return
        self.var_emu.set(emu)
        self._update_status(tl("{emu} の履歴を取得中…", emu=emu))
        self._run(lambda: core.vehicle_history(self.api, emu, self.store), self._show_vehicle)

    def _show_vehicle(self, v):
        self.veh = v
        self.veh_rows = v["rows"]
        self.tv4.delete(*self.tv4.get_children())
        for i, r in enumerate(self.veh_rows):
            tag = ("none",) if r["label"] in (tl("記録なし"), tl("未取得")) else (() if r["known"] else ("unknown",))
            self.tv4.insert("", "end", iid=str(i), values=(
                r["day"], r["label"], r["state"], len(r["trains"]), r["first"], r["last"], " → ".join(r["trains"])),
                tags=tag)
        used = sum(1 for r in self.veh_rows if r["trains"])
        vn = self.store.get_note("vehicle", v["emu"])
        vdb = self.store.get_vehicle(v["emu"]) or {}
        vinfo = "   " + " / ".join(x for x in (tl("形式 {0}", vdb['model']) if vdb.get("model") else "",
                                              tl("所属 {0}", vdb['depot']) if vdb.get("depot") else "") if x) if vdb else ""
        self.lbl_summary.config(text=tl("{0}  ―  {used}日分の運用(取得できた範囲){vinfo}", v['emu'], used=used, vinfo=vinfo)
                                     + (tl("   ノート: {0}", vn['text'].replace(chr(10), ' / ')[:60]) if vn else ""))
        self.btn_veh_save.config(state="normal")
        self.nb.select(2)
        self._update_status(tl("橙色の運用は未保存です。ダブルクリックでその日の始発列車を検索します。"))

    def on_vehicle_save(self):
        if not self.veh:
            return
        self.store.add_chains(self.veh["chains"], self.veh["windows"])
        self._update_status(tl("{0} の{1}日分の記録を保存しました(Excelの車両運用に出ます)。", self.veh['emu'], len(self.veh['chains'])))

    def on_veh_dblclick(self):
        sel = self.tv4.selection()
        if not sel:
            return
        r = self.veh_rows[int(sel[0])]
        if not r["trains"]:
            return
        if r["known"] and r["label"] in self.store.d["diagrams"]:
            self._show_saved(self.store.d["diagrams"][r["label"]], tl("{0} の運用を表示しています。", r['day']))
        else:
            self.var_train.set(r["trains"][0])
            self.var_offline.set(False)
            self.on_search()

    # ------------------------------------------------------------ 発車表(表示)・列車の詳細
    def _line_names(self):
        with self.store.lock:
            return sorted({r.get("name") or eid[:8] for eid, r in self.store.cache_dict("rails").items()})

    def _refresh_view_stations(self):
        """発車表の駅の選択肢。路線を選んでいれば、その路線の取得済みの駅だけを、路線の順に出す。"""
        lines = self._line_names()
        self.cb_vline["values"] = [tl("(すべて)")] + lines
        if self.var_vline.get() not in [tl("(すべて)")] + lines:
            self.var_vline.set(tl("(すべて)"))
        names = [r["name"] for r in self.boards.stations() if r["loaded"]]
        ln = self.var_vline.get()
        if ln != tl("(すべて)"):
            with self.store.lock:
                kids = next(([x["kid"] for x in r["stations"] if x["kid"]] for eid, r in self.store.cache_dict("rails").items()
                             if (r.get("name") or eid[:8]) == ln), [])
            names = [self.boards.boards[k]["station"] for k in kids if k in self.boards.boards]
        self.cb_vst["values"] = names
        if names and self.var_vst.get() not in names:
            self.var_vst.set(tl("深圳") if tl("深圳") in names else names[0])
        self._refresh_view()
        if ln != tl("(すべて)") and not names:
            self.lbl_vcount.config(text=tl("路線「{ln}」の取得済みの駅がありません(「路線から選択…」で取得)", ln=ln))

    def _refresh_view(self):
        if self.busy:                      # 一括照合などの最中は、終わってから更新する
            self._view_dirty = True
            return
        self.tv6.delete(*self.tv6.get_children())
        self.view_rows = []
        kid = next((k for k, b in self.boards.boards.items() if b["station"] == self.var_vst.get()), None)
        if not kid:
            self.lbl_vcount.config(text=tl("取得済みの発車表がありません(「駅の設定」タブで取得)"))
            return
        rows = self.boards.view(kid)
        self.cb_vsvc["values"] = [tl("すべて")] + sorted({core.train_type(r["train"]) for r in rows})
        d, svc, chk = self.var_vdir.get(), self.var_vsvc.get(), self.var_vchk.get()
        q, t0 = self.var_vq.get().strip().upper(), self.var_vtime.get().strip()
        n_todo = n_bad = 0
        idx = self._depot_index() if self._has_depot_data() else None      # 車両DBがあるときだけ、所属を判定する
        for r in rows:
            role = r["role"]
            has_dep = role != tl("当駅終着")
            has_arr = role not in (tl("当駅始発"), tl("発車"))
            if (d == tl("発") and not has_dep) or (d == tl("着") and not has_arr):
                continue
            if d in (tl("当駅始発"), tl("当駅終着"), tl("途中停車")) and role != d:
                continue
            if svc != tl("すべて") and core.train_type(r["train"]) != svc:
                continue
            if t0 and r["time"] < t0:
                continue
            if q and q not in r["train"] and q not in r["from"] and q not in r["to"]:
                continue
            ci = self.store.check_info(r["train"])
            st = ci["status"] if ci else None
            if (chk == tl("未照合") and ci) or (chk == tl("照合済") and st != "ok") or \
                    (chk == tl("記録なし") and st not in ("novehicle", "notrain")):
                continue
            n_todo += 0 if ci else 1
            n_bad += 1 if st in ("novehicle", "notrain") else 0
            tag = ("bad",) if st in ("novehicle", "notrain") else ("part",) if (st == "ok" and ci.get("skipped")) else ()
            dg = self.store.find_by_train(r["train"])
            self.view_rows.append(r)
            self.tv6.insert("", "end", iid=str(len(self.view_rows) - 1), tags=tag, values=(
                tl("当駅始発") if role == tl("当駅始発") else r["arr"], tl("当駅終着") if role == tl("当駅終着") else r["dep"],
                r["train"], core.train_type_name(r["train"]), r["from"], r["to"], role,
                dg["name"] if dg else "", core.check_text(ci), self._today_text(dg, r["train"]),
                core.depot_text(idx.for_train(r["train"], dg["id"] if dg else None)) if idx else ""))
        self.lbl_vcount.config(text=tl("{0}本 / {1}本  (未照合 {n_todo}・記録なし {n_bad})  更新 {2}", len(self.view_rows), len(rows), self.boards.boards[kid]['update'], n_todo=n_todo, n_bad=n_bad))

    def _on_view_select(self):
        sel = self.tv6.selection()
        if sel:
            self._show_train(self.view_rows[int(sel[0])]["train"])

    def _show_train(self, no, switch=False):
        no = str(no).strip().upper()
        self.cur_train = no
        self.lbl_lines.config(text=self._lines_text.get(no, ""))
        self.tv8.delete(*self.tv8.get_children())
        self._request_today(no)
        r = self.store.get_route(no)
        if r:
            self._fill_route(r)
        else:
            self._fill_board_stops(no)
            self._request_route(no)
        if switch:
            self.nb.select(self.f6)

    def _fill_board_stops(self, no, note=tl("route取得中…")):
        """取得済みの発着表から集めた停車駅(routeが取れるまで、または取れなかったとき)。"""
        self.tv7.delete(*self.tv7.get_children())
        stops = self.boards.stops(no)
        for i, x in enumerate(stops, 1):
            self.tv7.insert("", "end", values=(i, x["station"], x["arr"], x["dep"], "", "", x["role"]))
        self._stop_src = tl("停車駅 {0}(取得済みの発着表から。{note})", len(stops), note=note)
        self._update_detail()

    def _fill_route(self, r):
        self.tv7.delete(*self.tv7.get_children())
        for i, x in enumerate(r["stops"], 1):
            name = x["name"] + (f" ({x['lname']})" if x.get("lname") else "")
            self.tv7.insert("", "end", values=(i, name, x["arr"], x["dep"],
                                               "" if x["stay"] is None else tl("{0}分", x['stay']), x["travel_txt"], x["role"]))
        self._stop_src = tl("停車駅 {0}(route API・{1})", len(r['stops']), r.get('fetched', ''))
        self._update_detail()

    def _route_failed(self, no, exc):
        why = tl("この列車のrouteデータがありません") if isinstance(exc, core.NotFound) else tl("routeを取得できませんでした: {exc}", exc=exc)
        self._fill_board_stops(no, note=why)

    def _request_route(self, no, force=False):
        if no in self._route_pending:
            return
        self._route_pending.add(no)

        def work():                      # 画面を止めないよう、別スレッドで取る
            try:
                res = core.get_route(no, self.boards, self.store, force=force)
            except Exception as e:  # noqa: BLE001
                res = e
            self.q.put(("route", no, res))

        threading.Thread(target=work, daemon=True).start()

    def on_route_refresh(self):
        if self.cur_train:
            self._fill_board_stops(self.cur_train)
            self._request_route(self.cur_train, force=True)

    def _update_detail(self):
        no = self.cur_train
        if not no:
            return
        e = self.boards.lookup(no)
        r = self.store.get_route(no)
        if e:
            route = f"{e['from']} → {e['to']}"
        elif r and r["stops"]:
            route = f"{r['stops'][0]['name']} → {r['stops'][-1]['name']}"
        else:
            route = tl("(取得済みの発車表に載っていません)")
        dg = self.store.find_by_train(no)
        ci = self.store.check_info(no)
        chk = core.check_text(ci)
        if ci and ci.get("status") in ("novehicle", "notrain") and ci.get("detail"):
            chk += f"【{ci['detail'][0]}{tl(' ほか') if len(ci['detail']) > 1 else ''} / {ci.get('at', '')}】"
        today = tl("   本日: {0}", self._today_text(dg, no) or tl('(取得中・未取得)')) if dg else ""
        dtxt = (core.depot_text(self._depot_index().for_train(no, dg["id"] if dg else None), counts=True)
                if self._has_depot_data() else "")
        today += tl("   所属(原則): {dtxt}", dtxt=dtxt) if dtxt else ""
        short = lambda n: n["text"].replace("\n", " / ")[:40]
        tn, dn = self.store.get_note("train", no), (self.store.get_note("diagram", dg["id"]) if dg else None)
        notes = (tl("   ノート(列車): {0}", short(tn)) if tn else "") + (tl("   ノート(運用): {0}", short(dn)) if dn else "")
        self.lbl_detail.config(text=tl("{no}  {0}  {route}   運用: {1}{today}   照合: {chk}   {2}{notes}", core.train_type_name(no), dg['name'] if dg else tl('未保存'), self._stop_src, no=no, route=route, today=today, chk=chk, notes=notes))

    # ------------------------------------------------------------ 車両DB・所属(原則)
    def _on_tab_changed(self, _e=None):
        if self.nb.select() == str(self.f11) and self._vdb_dirty:
            self._refresh_vdb()
        if self.nb.select() == str(self.f13) and self._tl_dirty:
            self._refresh_trains()

    # ------------------------------------------------------------ 列車一覧
    def _on_tl_later(self):
        if self._tl_timer:
            self.after_cancel(self._tl_timer)
        self._tl_timer = self.after(300, self._refresh_trains)

    def _refresh_trains(self):
        """列車番号の一覧を作る(C1, C2, … D1, … の順)。タブを開いたとき・絞り込みを変えたときに作り直す。"""
        self._tl_dirty = False
        if self._tl_timer:
            self.after_cancel(self._tl_timer)
            self._tl_timer = None
        rows = core.build_train_list(self.store, self.boards, core.NET.cache, "all" if self.var_tscope.get() == TL_ALL else "diagram")
        idx = self._depot_index() if self._has_depot_data() else None
        types = [tl("すべて")] + sorted({r["type"] for r in rows}, key=core.natural_key)
        self.cb_tsvc["values"] = types
        if self.var_tsvc.get() not in types:
            self.var_tsvc.set(tl("すべて"))
        q, svc = self.var_tq.get().strip().upper(), self.var_tsvc.get()
        self.tv13.delete(*self.tv13.get_children())
        self._tl_dg = {}
        for r in rows:
            if svc != tl("すべて") and r["type"] != svc:
                continue
            if q and q not in r["train"] and q not in r["dname"].upper():
                continue
            jt = idx.for_train(r["train"], r["did"] or None) if idx else None
            others = ([d for d, _ in idx.train(r["train"])["counts"]] + ([d for d, _ in idx.diagram(r["did"])["counts"]] if r["did"] else [])) if idx else []
            if not self._depot_pass(jt["depot"] if jt else "", others):
                continue
            ld = r["last_date"]
            last = (f"{int(ld[5:7])}/{int(ld[8:10])} {r['last_emu']}" if ld else "")
            self._tl_dg[r["train"]] = r["did"]
            self.tv13.insert("", "end", iid=r["train"], values=(
                r["train"], core.train_type_name(r["train"]), r["dname"], r["from"], r["dep"], r["to"], r["arr"],
                core.depot_text(jt), last, r["check"]))
        n, total = len(self.tv13.get_children()), len(rows)
        self.lbl_tcount.config(text=tl("{n}/{total}列車", n=n, total=total) if n != total else tl("{total}列車", total=total))

    def on_train_dblclick(self):
        sel = self.tv13.selection()
        if not sel:
            return
        train, did = sel[0], self._tl_dg.get(sel[0], "")
        d = self.store.d["diagrams"].get(did) if did else None
        if d:                                       # 運用に入っている列車 → その運用を開く
            self._show_saved(d, tl("{train} が入っている運用を表示しています。", train=train))
        else:                                       # なければ、この列車の運用を調べる
            self.var_train.set(train)
            self.nb.select(0)
            self.on_search()

    def _refresh_vdb(self):
        self._vdb_dirty = False
        known = core.known_vehicles(self.store, core.NET.cache)
        self._vuse = core.vehicle_usage(self.store)
        db = self.store.d["vehicles"]
        depots = self.store.depot_names()
        self.cb_fdepot["values"] = [tl("すべて"), tl("(未登録)")] + depots
        self.cb_edepot["values"] = depots
        self.cb_rdepot["values"] = depots
        self.cb_fmodel["values"] = [tl("すべて")] + sorted({(db.get(e) or {}).get("model") or core.emu_model(e) for e in known})
        fd, fm, q = self.var_fdepot.get(), self.var_fmodel.get(), self.var_fq.get().strip().upper()
        self.tv11.delete(*self.tv11.get_children())
        shown = 0
        for emu in known:
            v = db.get(emu) or {}
            model, dep = v.get("model") or core.emu_model(emu), v.get("depot", "")
            if (fd == tl("(未登録)") and dep) or (fd not in (tl("すべて"), tl("(未登録)")) and dep != fd) or (fm != tl("すべて") and model != fm):
                continue
            if q and not any(q in x.upper() for x in (emu, dep, v.get("tags", ""), v.get("note", ""))):
                continue
            u = self._vuse.get(emu)
            top = u["diagrams"].most_common(1)[0] if u and u["diagrams"] else None
            self.tv11.insert("", "end", iid=emu, tags=() if emu in db else ("none",), values=(
                emu, model, dep, v.get("bureau", ""), v.get("cars", ""), u["days"] if u else 0,
                tl("{0} {1}日", core.diagram_label(top[0]), top[1]) if top else "", (v.get("note", "") or "").replace("\n", " / ")[:30]))
            shown += 1
        self.lbl_fcount.config(text=tl("{shown}/{0}両 (登録{1}・未登録{2})", len(known), len(db), sum(1 for e in known if e not in db), shown=shown))
        self._refresh_vrules()
        if self._vsel and self.tv11.exists(self._vsel):
            self.tv11.selection_set(self._vsel)

    def _vdb_pick(self):
        sel = self.tv11.selection()
        if sel and sel[0] != self._vsel:
            self._vdb_load(sel[0])

    def _vdb_load(self, emu):
        self._vsel = emu
        v = self.store.get_vehicle(emu) or {}
        self.lbl_vsel.config(text=emu + ("" if v else tl("  (未登録: 保存すると車両DBに登録します)")))
        self.var_emodel.set(v.get("model") or core.emu_model(emu))
        for var, key in ((self.var_edepot, "depot"), (self.var_ebureau, "bureau"), (self.var_ecars, "cars"),
                         (self.var_esince, "since"), (self.var_etags, "tags")):
            var.set(v.get(key, ""))
        self.txt_enote.delete("1.0", "end")
        self.txt_enote.insert("1.0", v.get("note", ""))
        u = getattr(self, "_vuse", {}).get(emu)
        self.lbl_vuse.config(text=(tl("運用の実績: ") + tl("・").join(tl("{0} {n}日", core.diagram_label(l), n=n) for l, n in u["diagrams"].most_common(8))
                                   + tl("(計{0}日・最後 {1})", u['days'], u['last'])) if u else tl("運用の実績: まだありません"))

    def _vdb_save(self):
        if not self._vsel:
            return
        self.store.set_vehicle(self._vsel, {
            "model": self.var_emodel.get(), "depot": self.var_edepot.get(), "bureau": self.var_ebureau.get(),
            "cars": self.var_ecars.get(), "since": self.var_esince.get(), "tags": self.var_etags.get(),
            "note": self.txt_enote.get("1.0", "end").strip("\n")})
        self._update_status(tl("車両DBに保存しました: {0}", self._vsel))
        self._depot_changed()
        self._vdb_load(self._vsel)

    def _vdb_delete(self):
        if self._vsel and self.store.get_vehicle(self._vsel) and messagebox.askyesno(tl("車両DB"), tl("{0} を車両DBから消しますか?\n(運用の実績の記録は残ります)", self._vsel)):
            self.store.delete_vehicle(self._vsel)
            self._depot_changed()
            self._vdb_load(self._vsel)

    def _vdb_history(self):
        if self._vsel:
            self.var_emu.set(self._vsel)
            self.nb.select(2)
            self.on_vehicle()

    def _vdb_bulk(self):
        win = tk.Toplevel(self)
        win.title(tl("車両をまとめて登録"))
        win.transient(self)
        ttk.Label(win, text=tl("車両を、空白・改行・カンマで区切って貼り付けます。例: CR400BFBS-5348 CR400BFBS-5277 CR400BFBS-5279"),
                  wraplength=520, justify="left").pack(anchor="w", padx=8, pady=(8, 2))
        txt = tk.Text(win, height=6, width=64, wrap="word")
        txt.pack(padx=8)
        form = ttk.Frame(win)
        form.pack(fill="x", padx=8, pady=6)
        vd, vb, vc, vt, vn = (tk.StringVar() for _ in range(5))
        ttk.Label(form, text=tl("所属(動車所)")).grid(row=0, column=0, sticky="w")
        ttk.Combobox(form, textvariable=vd, values=self.store.depot_names(), width=20).grid(row=0, column=1, padx=6, pady=2)
        ttk.Label(form, text=tl("路局")).grid(row=0, column=2, sticky="w")
        ttk.Entry(form, textvariable=vb, width=14).grid(row=0, column=3, padx=6)
        ttk.Label(form, text=tl("両数")).grid(row=1, column=0, sticky="w")
        ttk.Entry(form, textvariable=vc, width=8).grid(row=1, column=1, sticky="w", padx=6, pady=2)
        ttk.Label(form, text=tl("タグ")).grid(row=1, column=2, sticky="w")
        ttk.Entry(form, textvariable=vt, width=14).grid(row=1, column=3, padx=6)
        ttk.Label(form, text=tl("備考")).grid(row=2, column=0, sticky="w")
        ttk.Entry(form, textvariable=vn, width=46).grid(row=2, column=1, columnspan=3, sticky="w", padx=6, pady=2)
        ttk.Label(win, text=tl("空の項目は、すでに登録してある値を変えません。"), foreground="#555555").pack(anchor="w", padx=8)

        def run():
            emus = core.parse_emu_list(txt.get("1.0", "end"))
            if not emus:
                messagebox.showinfo(tl("車両をまとめて登録"), tl("車両が見つかりません(例: CR400BFBS-5348)。"), parent=win)
                return
            self.store.set_vehicles(emus, {"depot": vd.get(), "bureau": vb.get(), "cars": vc.get(), "tags": vt.get(), "note": vn.get()})
            win.destroy()
            self._update_status(tl("{0}両を車両DBに登録しました。", len(emus)))
            self._depot_changed()

        bar = ttk.Frame(win)
        bar.pack(fill="x", padx=8, pady=8)
        ttk.Button(bar, text=tl("登録"), command=run).pack(side="right")
        ttk.Button(bar, text=tl("閉じる"), command=win.destroy).pack(side="right", padx=6)

    def _vdb_site(self):
        """車両データベースのサイト(emu.passearch.info)から、検索結果の全ページを取得して車両DBに読み込む。"""
        win = tk.Toplevel(self)
        win.title(tl("サイトから車両DBに取得"))
        win.transient(self)
        ttk.Label(win, text=tl("車両データベースのサイト(emu.passearch.info)の検索結果を全ページ取得して、路局・所属・両数・備考を車両DBに入れます。"),
                  wraplength=600, justify="left").pack(anchor="w", padx=8, pady=(8, 2))
        ttk.Label(win, text=tl("キーワードは、サイトの表記(簡体字)で入れます。例: 車型 CR200J、路局 济南局集团、車組号 1001(または CRH1A-1001)"),
                  wraplength=600, justify="left", foreground="#555555").pack(anchor="w", padx=8, pady=(0, 4))
        form = ttk.Frame(win)
        form.pack(fill="x", padx=8, pady=4)
        kinds = list(core.PASSEARCH_KINDS.items())
        vk, vq, vo, vf = tk.StringVar(value=kinds[0][1]), tk.StringVar(), tk.BooleanVar(value=False), tk.BooleanVar(value=False)
        ttk.Label(form, text=tl("検索の種類")).grid(row=0, column=0, sticky="w")
        ttk.Combobox(form, textvariable=vk, values=[n for _, n in kinds], width=10, state="readonly").grid(row=0, column=1, padx=6, pady=2, sticky="w")
        ttk.Label(form, text=tl("キーワード")).grid(row=0, column=2, sticky="w")
        e = ttk.Entry(form, textvariable=vq, width=22)
        e.grid(row=0, column=3, padx=6)
        e.focus_set()
        ttk.Checkbutton(win, text=tl("すでに登録してある路局・所属・両数も、サイトの値で置き換える(備考は、空のときだけ入れます)"),
                        variable=vo).pack(anchor="w", padx=8)
        ttk.Checkbutton(win, text=tl("保存データを使わず、サイトから取り直す"), variable=vf).pack(anchor="w", padx=8)

        def run():
            kind = next(k for k, n in kinds if n == vk.get())
            kw = vq.get().strip()
            if not kw:
                messagebox.showinfo(tl("サイトから取得"), tl("キーワードを入れてください。"), parent=win)
                return
            overwrite, force = vo.get(), vf.get()
            win.destroy()
            self.cancel.clear()

            def work():
                rows = core.fetch_passearch(kind, kw, force=force, cancel=self.cancel.is_set,
                                            progress=lambda s: self.q.put(("msg", s, None)))
                return rows, core.import_passearch(self.store, rows, overwrite=overwrite), self.cancel.is_set()

            def done(res):
                rows, r, stopped = res
                self._update_status(tl("車両DBに読み込みました: {0}両(新規 {1}・更新 {2}・変更なし {3})", len(rows), r['new'], r['updated'], r['unchanged'])
                                    + (tl("。中止したので、途中までです") if stopped else "") + tl("・{0}", core.NET.text()))
                self._depot_changed()

            def fail(exc):
                self._update_status(tl("車両DBのサイトから取得できませんでした"))
                messagebox.showerror(tl("サイトから取得"), str(exc))

            self._update_status(tl("車両DBのサイトから取得中…"))
            self._run(work, done, on_error=fail, cancellable=True)

        bar = ttk.Frame(win)
        bar.pack(fill="x", padx=8, pady=8)
        ttk.Button(bar, text=tl("取得"), command=run).pack(side="right")
        ttk.Button(bar, text=tl("閉じる"), command=win.destroy).pack(side="right", padx=6)
        win.bind("<Return>", lambda e: run())

    def _vdb_csv_import(self):
        path = filedialog.askopenfilename(title=tl("車両DBのCSVを読み込む"), filetypes=[("CSV", "*.csv"), (tl("すべて"), "*.*")])
        if not path:
            return
        try:
            with open(path, encoding="utf-8-sig") as f:
                r = core.import_vehicles_csv(self.store, f.read())
        except (OSError, UnicodeDecodeError) as e:
            messagebox.showerror(tl("車両DB"), tl("読み込めませんでした: {e}", e=e))
            return
        messagebox.showinfo(tl("車両DB"), tl("読み込みました: 新規 {0}両・更新 {1}両・飛ばした行 {2}", r['new'], r['updated'], r['skipped']))
        self._depot_changed()

    def _vdb_csv_export(self):
        path = filedialog.asksaveasfilename(title=tl("車両DBをCSVに書き出す"), defaultextension=".csv", initialfile="vehicles.csv",
                                            filetypes=[("CSV", "*.csv")])
        if not path:
            return
        with open(path, "w", encoding="utf-8-sig", newline="") as f:      # ExcelでそのままUTF-8として開ける
            f.write(core.vehicles_csv(self.store, core.NET.cache))
        self._update_status(tl("車両DBを書き出しました: {path}", path=path))

    def _vehicle_open(self, emu):
        emu = (emu or "").strip()
        if not emu:
            messagebox.showinfo(tl("車両DB"), tl("車両を入れてください。"))
            return
        self.nb.select(self.f11)
        self.nb_vdb.select(0)
        self.var_fdepot.set(tl("すべて"))
        self.var_fmodel.set(tl("すべて"))
        self.var_fq.set(emu)
        self._vsel = None
        self._refresh_vdb()
        if self.tv11.exists(emu):
            self.tv11.selection_set(emu)
        self._vdb_load(emu)

    def _refresh_vrules(self):
        idx = self._depot_index()
        cnt = lambda j: tl("・").join(f"{d} {n}" for d, n in j["counts"]) + (tl("・(未登録 {0})", j['unknown']) if j["unknown"] else "")
        self.tv12.delete(*self.tv12.get_children())
        with self.store.lock:
            rules, diagrams = dict(self.store.d["rules"]), sorted(self.store.d["diagrams"].items(), key=lambda kv: core.natural_key(kv[0]))
        for key, rule in sorted(rules.items(), key=lambda kv: (kv[0].partition(":")[0], core.natural_key(kv[0].partition(":")[2]))):
            kind, _, target = key.partition(":")
            j = idx.train(target) if kind == "train" else idx.diagram(target)
            self.tv12.insert("", "end", iid=f"rule:{key}", tags=("rule",), values=(
                tl("列車") if kind == "train" else tl("運用"), target if kind == "train" else core.diagram_name(target), rule["depot"], tl("規則"),
                j["share"], cnt(j), rule.get("note", "")))
        for did, d in diagrams:
            if f"diagram:{did}" in rules:
                continue
            j = idx.diagram(did)
            self.tv12.insert("", "end", iid=f"dg:{did}", values=(tl("運用"), d["name"], j["depot"] or "—", j["source"], j["share"], cnt(j), ""))

    def _vrule_pick(self):
        sel = self.tv12.selection()
        if not sel:
            return
        kind, _, rest = sel[0].partition(":")
        if kind == "rule":
            k, _, target = rest.partition(":")
            rule = self.store.get_rule(k, target) or {}
            self.cb_rkind.set(tl("列車") if k == "train" else tl("運用"))
            self.var_rtarget.set(target)
            self.var_rdepot.set(rule.get("depot", ""))
            self.var_rnote.set(rule.get("note", ""))
        else:                                                  # 判定の行 → 運用の規則を、その運用で作る下書き
            self.cb_rkind.set(tl("運用"))
            self.var_rtarget.set(rest)
            self.var_rdepot.set("")
            self.var_rnote.set("")

    def _rule_key(self):
        kind = "train" if self.cb_rkind.get() == tl("列車") else "diagram"
        target = self.var_rtarget.get().strip().upper() if kind == "train" else core.diagram_id(self.var_rtarget.get())
        return kind, target

    def _vrule_save(self):
        kind, target = self._rule_key()
        if not target or not self.var_rdepot.get().strip():
            messagebox.showinfo(tl("規則"), tl("対象(列車番号・運用)と所属を入れてください。"))
            return
        self.store.set_rule(kind, target, self.var_rdepot.get(), self.var_rnote.get())
        self._update_status(tl("規則を保存しました: {0} {target} → {1}", self.cb_rkind.get(), self.var_rdepot.get().strip(), target=target))
        self._depot_changed()

    def _vrule_delete(self):
        kind, target = self._rule_key()
        if target and self.store.get_rule(kind, target):
            self.store.set_rule(kind, target, "")
            self._depot_changed()

    def _vlookup_train(self):
        train = self.var_rlook.get().strip().upper()
        if not train:
            return
        dg = self.store.find_by_train(train)
        j = self._depot_index().for_train(train, dg["id"] if dg else None)
        counts = tl("・").join(f"{d} {n}" for d, n in j["counts"]) or tl("所属が分かる充当はありません")
        self.lbl_rlook.config(text=tl("{train}: {0}   内訳: {counts}", core.depot_text(j, counts=True) or tl('判定できません'), train=train, counts=counts)
                                   + (tl("(未登録 {0})", j['unknown']) if j["unknown"] else "") + (tl("   運用: {0}", dg['name']) if dg else ""))

    # ------------------------------------------------------------ ノート・連携
    KINDS = {"diagram": tl("運用"), "train": tl("列車"), "vehicle": tl("車両")}

    def _refresh_notes_tab(self):
        """ノート・連携の一覧。運用は全部(出庫駅・入庫駅・翌日の運用つき)、列車・車両はノートのあるものだけ。"""
        self._nd = core.next_day_map(self.store, self.boards)
        with self.store.lock:
            notes, diagrams = dict(self.store.d["notes"]), sorted(self.store.d["diagrams"].items(), key=lambda kv: core.natural_key(kv[0]))
        short = lambda t: t.replace("\n", " / ")[:40]
        self._note_busy = True
        try:
            self.tv10.delete(*self.tv10.get_children())
            for did, d in diagrams:
                m, nt = self._nd.get(did, {}), notes.get(f"diagram:{did}")
                nxt = m.get("next", "") + (f" ({m['source']})" if m.get("next") and m.get("source") else "")
                self.tv10.insert("", "end", iid=f"diagram:{did}", values=(
                    tl("運用"), d["name"], m.get("start", ""), m.get("stable", ""), nxt, short(nt["text"]) if nt else ""))
            for key, rec in sorted(notes.items(), key=lambda kv: (kv[0].partition(":")[0], core.natural_key(kv[0].partition(":")[2]))):
                kind, _, ident = key.partition(":")
                if kind != "diagram":
                    self.tv10.insert("", "end", iid=key, values=(self.KINDS.get(kind, kind), ident, "", "", "", short(rec["text"])))
            cur = self._note_target
            if cur and self.tv10.exists(f"{cur[0]}:{cur[1]}"):
                self.tv10.selection_set(f"{cur[0]}:{cur[1]}")
        finally:
            self._note_busy = False
        self.cb_nnext["values"] = [tl("(自動: 実績)")] + [d["name"] for _, d in diagrams]

    def _note_pick(self):
        sel = self.tv10.selection()
        if self._note_busy or not sel:
            return
        kind, _, ident = sel[0].partition(":")
        if (kind, ident) != self._note_target:
            self._set_note_target(kind, ident)

    def _note_open_typed(self):
        kind = {v: k for k, v in self.KINDS.items()}.get(self.cb_nkind.get(), "diagram")
        self._note_open(kind, self.var_nid.get())

    def _note_open(self, kind, ident):
        ident = str(ident).strip()
        if kind == "diagram":
            ident = core.diagram_id(ident)
        if not ident:
            messagebox.showinfo(tl("ノート"), tl("対象(列車番号・車両・運用)を入れてください。"))
            return
        self.nb.select(self.f10)
        self._set_note_target(kind, ident)

    def _set_note_target(self, kind, ident):
        self._note_target = (kind, ident)
        self.lbl_nt.config(text=f"{self.KINDS[kind]}: {ident}")
        self.cb_nkind.set(self.KINDS[kind])
        self.var_nid.set(ident)
        nt = self.store.get_note(kind, ident)
        self.txt_note.delete("1.0", "end")
        if nt:
            self.txt_note.insert("1.0", nt["text"])
        is_dg = kind == "diagram"
        for w in self.fr_link.winfo_children():
            if w.winfo_class() in ("TEntry", "TCombobox"):
                w.config(state="normal" if is_dg else "disabled")
        lk = (self.store.get_link(ident) or {}) if is_dg else {}
        self.var_nstable.set(lk.get("stable", ""))
        self.var_nnext.set(lk.get("next", ""))
        if is_dg:
            m = self._nd.get(ident, {})
            self.lbl_nauto.config(text=tl("自動: 出庫 {0} / 入庫 {1}", m.get('start') or '—', m.get('stable_auto') or '—'))
            st = m.get("stats") or []
            txt = (tl("翌日の実績: ") + tl("・").join(tl("{lab} {n}回", lab=core.diagram_name(lab) if lab in self.store.d['diagrams'] else lab, n=n) for lab, n in st)
                   + tl("(計{0}件)", m.get('total', 0))) if st else tl("翌日の実績: まだありません(車両の記録を保存すると集計されます)")
            cands = core.link_candidates(self.store, self.boards, ident)
            if cands:
                txt += tl("\n入庫駅から始まる運用: ") + tl("・").join(core.diagram_name(c) for c in cands)
            self.lbl_nstats.config(text=txt)
        else:
            self.lbl_nauto.config(text="")
            self.lbl_nstats.config(text=tl("(日をまたぐ連携は、運用のノートで使います)"))
        key = f"{kind}:{ident}"
        if self.tv10.exists(key):
            self.tv10.selection_set(key)

    def _note_save(self):
        if not self._note_target:
            return
        kind, ident = self._note_target
        self.store.set_note(kind, ident, self.txt_note.get("1.0", "end"), flush=False)
        if kind == "diagram":
            nxt = self.var_nnext.get().strip()
            self.store.set_link(ident, stable=self.var_nstable.get(), nxt="" if nxt.startswith(tl("(自動")) else nxt, flush=False)
        self.store.flush()
        self._refresh_saved()
        self._refresh_today_tab()
        self._set_note_target(kind, ident)
        self._update_status(tl("ノート・連携を保存しました: {0} {ident}", self.KINDS[kind], ident=ident))

    def _note_clear(self):
        if not self._note_target:
            return
        kind, ident = self._note_target
        if not messagebox.askyesno(tl("ノート"), tl("{0} {ident} のノートと連携を消しますか?", self.KINDS[kind], ident=ident)):
            return
        self.store.set_note(kind, ident, "", flush=False)
        if kind == "diagram":
            self.store.set_link(ident, "", "", flush=False)
        self.store.flush()
        self._refresh_saved()
        self._refresh_today_tab()
        self._set_note_target(kind, ident)

    def on_saved_note(self):
        d = self._selected_saved()
        if d:
            self._note_open("diagram", d["id"])

    # ------------------------------------------------------------ 本日の充当
    def _today_text(self, dg, train):
        c = self.today_cache.get(dg["id"]) if dg else None
        return core.prediction_text(c[1]["per_train"].get(train)) if c else ""

    def _refresh_today_column(self):
        for iid in self.tv6.get_children():
            r = self.view_rows[int(iid)]
            self.tv6.set(iid, "today", self._today_text(self.store.find_by_train(r["train"]), r["train"]))

    def _refresh_today_tab(self):
        self.tv9.delete(*self.tv9.get_children())
        self.tv9b.delete(*self.tv9b.get_children())
        with self.store.lock:
            diagrams = sorted(self.store.d["diagrams"].items(), key=lambda kv: core.natural_key(kv[0]))
        nd = self._nd or core.next_day_map(self.store, self.boards)
        preds = {did: self.today_cache[did][1] for did, _ in diagrams if did in self.today_cache}
        idx = self._depot_index() if self._has_depot_data() else None
        assigned = {p["emu"] for p in preds.values() if p["emu"]}          # 今日すでに、どこかの運用に入っている車両
        for did, d in diagrams:
            if not self._depot_ok(did, idx):
                continue
            m = nd.get(did, {})
            nxt = m.get("next", "") + (f" ({m['source']})" if m.get("next") and m.get("source") else "")
            dtxt = core.depot_text(idx.diagram(did)) if idx else ""
            p = preds.get(did)
            if not p:
                self.tv9.insert("", "end", iid=did, values=(d["name"], "", tl("未取得"), "", "", "", m.get("stable", ""), nxt, dtxt, ""), tags=("none",))
                continue
            state = (tl("競合あり") if p["conflict"] else tl("未走行") if not p["emu"] else
                     tl("全て走行済み") if not p["next"] else tl("走行中"))
            evi = " ".join(f"{e['train']} {e['time']}" for e in p["evidence"][-4:])
            emu_txt, cand = p["emu"] or "—", ""
            if p["emu"] and idx and idx.vehicle_depot(p["emu"]):
                emu_txt += f" [{idx.vehicle_depot(p['emu'])}]"
            if not p["emu"] and idx:                                          # まだ走っていない運用に、入りそうな車両
                cs = core.candidate_vehicles(idx, did, exclude=assigned)
                cand = tl("・").join(f"{e}" + (tl("({n}日)", n=n) if n else "") for e, n in cs)
            self.tv9.insert("", "end", iid=did, tags=("bad",) if p["conflict"] else ("none",) if not p["emu"] else (),
                            values=(d["name"], emu_txt, state, f"{len(p['done'])}/{p['total']}", evi,
                                    f"{p['next']} ({p['next_time']})" if p["next"] else "—", m.get("stable", ""), nxt, dtxt, cand))
        for b, x in sorted(core.tomorrow_assignments(nd, preds).items(), key=lambda kv: core.natural_key(kv[0])):
            self.tv9b.insert("", "end", tags=("bad",) if x["conflict"] else (), values=(
                self.store.d["diagrams"][b]["name"], x["emu"], core.diagram_name(x['from']) + (tl("  【競合あり】") if x["conflict"] else "")))

    def _request_today(self, no):
        """選んだ列車の運用について、今日の充当記録を背景で取る(10分以内に取っていれば取らない)。"""
        dg = self.store.find_by_train(no)
        if not dg:
            return
        did = dg["id"]
        c = self.today_cache.get(did)
        if (c and time.time() - c[0] < 600) or did in self._today_pending:
            return
        self._today_pending.add(did)

        def work():
            try:
                res = (time.time(), core.predict_diagram_today(self.api, dg))
            except Exception as e:  # noqa: BLE001
                res = e
            self.q.put(("today", did, res))

        threading.Thread(target=work, daemon=True).start()

    def on_today_refresh(self):
        with self.store.lock:
            diagrams = list(self.store.d["diagrams"].values())
        if not diagrams:
            messagebox.showinfo(tl("本日の充当"), tl("保存済みの運用がありません。先に運用を保存してください。"))
            return
        self.api.invalidate("train/")                  # 更新ボタン: 保存データを使わず、今日の記録を取り直す
        self.cancel.clear()
        self._update_status(tl("本日の充当を取得中…({0}運用)", len(diagrams)))

        def work():
            n = 0
            for i, d in enumerate(diagrams, 1):
                if self.cancel.is_set():
                    break
                pred = core.predict_diagram_today(
                    self.api, d, progress=lambda s, i=i: self.q.put(("msg", tl("本日の充当 {i}/{0}  {s}", len(diagrams), i=i, s=s), None)),
                    cancel=self.cancel.is_set)
                self.today_cache[d["id"]] = (time.time(), pred)
                n += 1
            return n

        self._run(work, self._today_done, cancellable=True)

    def _today_done(self, n):
        self._refresh_today_tab()
        self._refresh_today_column()
        self._update_detail()
        self.lbl_today.config(text=tl("更新: {0}  運用日 {1}", time.strftime('%H:%M:%S'), core.china_today().isoformat()))
        self._update_status(tl("本日の充当を{n}運用ぶん更新しました。", n=n))

    def on_today_dblclick(self):
        sel = self.tv9.selection()
        d = self.store.d["diagrams"].get(sel[0]) if sel else None
        if d:
            self._show_saved(d, tl("保存済みの運用を表示しています。"))

    # ------------------------------------------------------------ 経由路線の推測・路線から駅を選ぶ
    def on_infer_lines(self):
        no = self.cur_train
        if not no:
            return
        self.cancel.clear()
        self._update_status(tl("経由路線を推測中…"))

        def work():
            route = core.get_route(no, self.boards, self.store)
            return core.infer_train_lines(route, self.store, progress=lambda s: self.q.put(("msg", s, None)),
                                          cancel=self.cancel.is_set)

        self._run(work, lambda res: self._show_lines(no, res), cancellable=True)

    def _show_lines(self, no, res):
        if res["lines"]:
            txt = tl("経由路線(推測): ") + " → ".join(
                tl("{0}({1}〜{2} {3}駅)", l['name'], l['stops'][0], l['stops'][-1], len(l['stops'])) for l in res["lines"])
        else:
            txt = tl("経由路線: 推測できませんでした")
        if res["uncovered"]:
            txt += tl("   路線が分からない駅: {0}{1}", tl('・').join(res['uncovered'][:6]), '…' if len(res['uncovered']) > 6 else '')
        self._lines_text[no] = txt
        if no == self.cur_train:
            self.lbl_lines.config(text=txt)
        self._update_status(tl("経由路線を推測しました。"))

    def open_line_dialog(self):
        win = tk.Toplevel(self)
        win.title(tl("路線から駅を選ぶ"))
        win.geometry("840x520")
        win.transient(self)
        name2kid = {}
        for r in self.boards.stations():
            name2kid.setdefault(r["name"], r["kid"])
        top = ttk.Frame(win)
        top.pack(fill="x", padx=8, pady=6)
        ttk.Label(top, text=tl("基準の駅")).pack(side="left")
        cur = self.var_vst.get()
        var = tk.StringVar(value=cur if cur in name2kid else (tl("深圳") if tl("深圳") in name2kid else ""))
        cbx = ttk.Combobox(top, textvariable=var, values=list(name2kid), width=14)
        cbx.pack(side="left", padx=4)
        top2 = ttk.Frame(win)
        top2.pack(fill="x", padx=8, pady=(0, 4))
        ttk.Label(top2, text=tl("URLまたはID")).pack(side="left")
        urlvar = tk.StringVar()
        ttk.Entry(top2, textvariable=urlvar, width=56).pack(side="left", padx=4)
        ttk.Button(top2, text=tl("開く"), command=lambda: open_url()).pack(side="left")
        ttk.Label(top2, text=tl("路線 …/rail/ID ・ 駅 …/geo/ID(IDだけでも可)")).pack(side="left", padx=6)
        lbl = ttk.Label(win, text=tl("駅を選んで「路線を調べる」を押すか、路線・駅のURLを貼り付けてください。"))
        lbl.pack(fill="x", padx=8)
        body = ttk.Frame(win)
        body.pack(fill="both", expand=True, padx=8, pady=6)
        left = ttk.Frame(body)
        left.pack(side="left", fill="both", expand=True)
        ttk.Label(left, text=tl("路線(前の駅 / 次の駅)")).pack(anchor="w")
        lb1 = tk.Listbox(left, exportselection=False, width=46)
        lb1.pack(fill="both", expand=True)
        right = ttk.Frame(body)
        right.pack(side="left", fill="both", expand=True, padx=(8, 0))
        ttk.Label(right, text=tl("路線の駅(●取得済み ○未取得 −IDなし)")).pack(anchor="w")
        lb2 = tk.Listbox(right, exportselection=False, selectmode="extended", width=34)
        lb2.pack(fill="both", expand=True)
        st = {"lines": [], "stations": [], "eid": "", "rail": ""}

        def mark(x):
            return "−" if not x["kid"] else "●" if x["kid"] in self.boards.boards else "○"

        def fill_stations():
            sel = lb2.curselection()
            lb2.delete(0, "end")
            for x in st["stations"]:
                lb2.insert("end", f"{mark(x)} {x['name']}    {x['mileage']}")
            for i in sel:
                lb2.selection_set(i)

        def show_lines(res):
            if not win.winfo_exists():
                return
            st["lines"] = res["lines"]
            lb1.delete(0, "end")
            lb2.delete(0, "end")
            for l in res["lines"]:
                prev = tl("・").join(x["adj"] for x in l["prev"] if x["adj"]) or "—"
                nxt = tl("・").join(x["adj"] for x in l["next"] if x["adj"]) or "—"
                lb1.insert("end", f"{l['name']}    {prev} / {nxt}")
            lbl.config(text=tl("{0}: {1}路線。路線を選ぶと、その駅一覧が出ます。", var.get(), len(res['lines'])) if res["lines"]
                       else tl("路線が見つかりません。"))

        def find_lines():
            kid = name2kid.get(var.get().strip())
            if not kid:
                lbl.config(text=tl("駅が見つかりません。先に「駅名で検索して追加」で追加してください。"))
                return
            self._update_status(tl("路線を調べています…"))
            self._run(lambda: core.get_station_lines(kid, self.store), show_lines)

        def show_stations(r, eid=""):
            if not win.winfo_exists():
                return
            st["stations"], st["eid"], st["rail"] = r["stations"], eid, (r.get("name") or eid[:8])
            self.cb_vline["values"] = [tl("(すべて)")] + self._line_names()
            for x in r["stations"]:
                if x["kid"]:
                    self.boards.known.setdefault(x["kid"], x["name"])
            fill_stations()
            lbl.config(text=tl("{0}: {1}駅。取得する駅を選んでください(複数可)。", r.get('name', ''), len(r['stations'])))

        def pick_line(_e=None):
            sel = lb1.curselection()
            if sel and st["lines"][sel[0]]["eid"]:
                eid = st["lines"][sel[0]]["eid"]
                self._run(lambda: core.get_line(eid, self.store), lambda r, eid=eid: show_stations(r, eid))

        def opened(res):
            what, ident, data = res
            if not win.winfo_exists():
                return
            if what == "rail":
                show_stations(data, ident)
                return
            nm = data.get("name") or ident[:8]
            self.boards.known.setdefault(ident, nm)
            name2kid[nm] = ident
            cbx["values"] = list(name2kid)
            var.set(nm)
            show_lines(data)

        def open_url():
            kind, ident = core.parse_ids(urlvar.get())
            if not ident:
                lbl.config(text=tl("URL(…/rail/… か …/geo/…)、または32桁のIDを貼り付けてください。"))
                return

            def work():
                try:
                    if kind == "geo":
                        return ("station", ident, core.get_station_lines(ident, self.store))
                    try:
                        return ("rail", ident, core.get_line(ident, self.store))
                    except core.NotFound:
                        if kind == "rail":
                            raise
                        return ("station", ident, core.get_station_lines(ident, self.store))   # IDだけのときは駅も試す
                except core.NotFound:
                    raise core.NotFound(tl("該当する路線・駅のデータが見つかりません(URLやIDを確認してください)"))

            self._update_status(tl("開いています…"))
            self._run(work, opened)

        def filter_board():
            if not st["eid"]:
                lbl.config(text=tl("先に路線を開いてください(路線を選ぶか、路線のURLを貼り付けます)。"))
                return
            self.var_vline.set(st["rail"])
            self._refresh_view_stations()
            self.nb.select(self.f6)

        def fetch_sel():
            picked = [st["stations"][i] for i in lb2.curselection() if st["stations"][i]["kid"]]
            if not picked:
                lbl.config(text=tl("駅を選んでください(駅IDのない駅は取得できません)。"))
                return
            for x in picked:
                self.boards.known[x["kid"]] = x["name"]
            self._fetch_boards([x["kid"] for x in picked])

        def show_board():
            for i in lb2.curselection():
                x = st["stations"][i]
                if x["kid"] in self.boards.boards:
                    self.var_vst.set(self.boards.boards[x["kid"]]["station"])
                    self._refresh_view()
                    self.nb.select(self.f6)
                    return
            lbl.config(text=tl("取得済み(●)の駅を選んでください。"))

        ttk.Button(top, text=tl("路線を調べる"), command=find_lines).pack(side="left", padx=4)
        bar = ttk.Frame(win)
        bar.pack(fill="x", padx=8, pady=(0, 8))
        ttk.Button(bar, text=tl("選んだ駅の発着表を取得"), command=fetch_sel).pack(side="left")
        ttk.Button(bar, text=tl("この駅を発車表に表示"), command=show_board).pack(side="left", padx=6)
        ttk.Button(bar, text=tl("この路線で発車表を絞り込む"), command=filter_board).pack(side="left")
        ttk.Button(bar, text=tl("閉じる"), command=win.destroy).pack(side="right")
        lb1.bind("<<ListboxSelect>>", pick_line)
        self._board_listeners.append(fill_stations)

    def open_settings(self):
        net = core.NET
        s = net.settings
        win = tk.Toplevel(self)
        win.title(tl("取得間隔と保存データ"))
        win.transient(self)
        body = ttk.Frame(win, padding=12)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text=tl("URLから取得した情報は、すべて保存します。取得から下の時間以上たったものだけ、URLから取り直します\n"
                             "(それまでは保存データを使い、通信しません)。0 = いつも取り直す。"), justify="left").grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, 8))
        vs = {}
        for i, (cat, label) in enumerate(core.CATEGORY_LABELS.items(), 1):
            ttk.Label(body, text=label).grid(row=i, column=0, sticky="w", pady=2)
            vs[cat] = tk.StringVar(value=f"{s.hours(cat):g}")
            ttk.Spinbox(body, from_=0, to=24 * 365, increment=1, textvariable=vs[cat], width=8).grid(row=i, column=1, padx=8)
            ttk.Label(body, text=tl("時間")).grid(row=i, column=2, sticky="w")
        r = len(core.CATEGORY_LABELS) + 1
        v_int = tk.StringVar(value=f"{s.d['interval']:g}")
        ttk.Label(body, text=tl("通信と通信の間の最小間隔")).grid(row=r, column=0, sticky="w", pady=(10, 2))
        ttk.Spinbox(body, from_=0, to=60, increment=0.1, textvariable=v_int, width=8).grid(row=r, column=1, padx=8, pady=(10, 2))
        ttk.Label(body, text=tl("秒")).grid(row=r, column=2, sticky="w", pady=(10, 2))
        v_off, v_alw = tk.BooleanVar(value=s.d["offline"]), tk.BooleanVar(value=s.d["always_network"])
        ttk.Checkbutton(body, text=tl("保存データだけを使う(通信しない)"), variable=v_off).grid(row=r + 5, column=0, columnspan=3, sticky="w")
        v_sh, v_dm = tk.StringVar(value=f"{s.d.get('depot_share', 0.6) * 100:g}"), tk.StringVar(value=f"{s.d.get('depot_min', 3)}")
        ttk.Label(body, text=tl("所属(原則)とみなす割合(所属が分かる充当のうち、最も多い所属)")).grid(row=r + 3, column=0, sticky="w", pady=2)
        ttk.Spinbox(body, from_=10, to=100, increment=5, textvariable=v_sh, width=8).grid(row=r + 3, column=1, padx=8, pady=2)
        ttk.Label(body, text=tl("%以上")).grid(row=r + 3, column=2, sticky="w", pady=2)
        ttk.Label(body, text=tl("所属(原則)の判定に必要な、所属が分かる充当の件数")).grid(row=r + 4, column=0, sticky="w", pady=2)
        ttk.Spinbox(body, from_=1, to=100, increment=1, textvariable=v_dm, width=8).grid(row=r + 4, column=1, padx=8, pady=2)
        ttk.Label(body, text=tl("件以上")).grid(row=r + 4, column=2, sticky="w", pady=2)
        v_wk = tk.StringVar(value=f"{s.d.get('batch_workers', 4)}")
        ttk.Label(body, text=tl("一括照合で並行して照合する列車の数")).grid(row=r + 2, column=0, sticky="w", pady=2)
        ttk.Spinbox(body, from_=1, to=16, increment=1, textvariable=v_wk, width=8).grid(row=r + 2, column=1, padx=8, pady=2)
        ttk.Label(body, text=tl("本(通信の最小間隔は、並行していても全体で守ります)")).grid(row=r + 2, column=2, sticky="w", pady=2)
        ttk.Checkbutton(body, text=tl("保存データがあっても、いつも通信する"), variable=v_alw).grid(row=r + 6, column=0, columnspan=3, sticky="w")
        v_xl = tk.StringVar(value=f"{s.d.get('excel_days', 31)}")
        ttk.Label(body, text=tl("Excelの車両運用に出す日数(0 = 記録のあるすべての日)")).grid(row=r + 1, column=0, sticky="w", pady=(10, 2))
        ttk.Spinbox(body, from_=0, to=3650, increment=10, textvariable=v_xl, width=8).grid(row=r + 1, column=1, padx=8, pady=(10, 2))
        ttk.Label(body, text=tl("日")).grid(row=r + 1, column=2, sticky="w", pady=(10, 2))
        if net.cache:
            st = net.cache.stats()
            info = (tl("保存先: {0}\n保存したURL {1}件(うち見つからなかったURL {2}件)・車両の記録 {3}件({4}両)・列車の記録 {5}件・{6}MB", net.cache.path, st['urls'], st['not_found'], st['emu_records'], st['emus'], st['train_records'], st['size_mb']))
        else:
            info = tl("保存しない設定で動いています。")
        ttk.Label(body, text=info, foreground="#555555", justify="left").grid(row=r + 7, column=0, columnspan=3, sticky="w", pady=8)

        def save():
            try:
                hours = {c: float(v.get()) for c, v in vs.items()}
                interval = float(v_int.get())
                xl_days = int(float(v_xl.get()))
                workers = int(float(v_wk.get()))
                share, dmin = float(v_sh.get()) / 100, int(float(v_dm.get()))
                if min(hours.values()) < 0 or interval < 0 or xl_days < 0 or workers < 1 or not 0 < share <= 1 or dmin < 1:
                    raise ValueError
            except ValueError:
                messagebox.showerror(tl("設定"), tl("時間と間隔には、0以上の数を入れてください。"), parent=win)
                return
            s.d["max_age_hours"].update(hours)
            s.d["interval"], s.d["offline"], s.d["always_network"] = interval, v_off.get(), v_alw.get()
            s.d["excel_days"], s.d["batch_workers"] = xl_days, workers
            s.d["depot_share"], s.d["depot_min"] = share, dmin
            s.save()
            self._update_status(tl("取得間隔の設定を保存しました。"))
            win.destroy()
            self._depot_changed()                          # 所属(原則)の判定のしきい値が変わったかもしれない

        def reset():
            for c, v in vs.items():
                v.set(f"{core.DEFAULT_SETTINGS['max_age_hours'][c]:g}")
            v_int.set(f"{core.DEFAULT_SETTINGS['interval']:g}")
            v_off.set(False)
            v_alw.set(False)
            v_xl.set(f"{core.DEFAULT_SETTINGS['excel_days']}")
            v_wk.set(f"{core.DEFAULT_SETTINGS['batch_workers']}")
            v_sh.set(f"{core.DEFAULT_SETTINGS['depot_share'] * 100:g}")
            v_dm.set(f"{core.DEFAULT_SETTINGS['depot_min']}")

        bar = ttk.Frame(body)
        bar.grid(row=r + 8, column=0, columnspan=3, sticky="e")
        ttk.Button(bar, text=tl("初期値に戻す"), command=reset).pack(side="left", padx=4)
        ttk.Button(bar, text=tl("保存"), command=save).pack(side="left", padx=4)
        ttk.Button(bar, text=tl("閉じる"), command=win.destroy).pack(side="left")

    def on_batch(self):
        trains = list(dict.fromkeys(r["train"] for r in self.view_rows))
        if not trains:
            messagebox.showinfo(tl("一括照合"), tl("照合する列車がありません。発車表で駅を選び、必要なら種別などで絞り込んでください。"))
            return
        skip = self.var_skip.get()
        todo = [t for t in trains if not (skip and self.store.is_checked(t))]
        mins = max(1, round(len(todo) * 0.7 / 60))
        if not messagebox.askyesno(tl("一括照合"), tl("表示中の{0}本のうち、{1}本を照合します(目安 {mins}分)。\n運用は自動で保存され、記録のなかった列車も覚えます。\n\n続けますか?", len(trains), len(todo), mins=mins)):
            return
        try:
            days = max(1, min(30, int(self.var_days.get())))
        except (tk.TclError, ValueError):
            days = 10
        self.cancel.clear()
        self._update_status(tl("一括照合を開始…"))
        self._run(lambda: core.batch_check(self.api, trains, self.store, self.boards, days, skip,
                                           progress=lambda s: self.q.put(("msg", s, None)), cancel=self.cancel.is_set),
                  self._batch_done, on_error=self._batch_failed, cancellable=True)

    def on_cancel(self):
        self.cancel.set()
        self._update_status(tl("中止しています…(いまの列車の処理が終わるまでお待ちください)"))

    def _batch_done(self, st):
        self._refresh_saved()
        msg = (tl("保存 {0}件 / 飛ばし {1} / 車両記録なし {2} / 列車記録なし {3} / 通信エラー {4}", st['saved'], st['skipped'], st['novehicle'], st['notrain'], st['error']) + (tl("  (中止しました)") if st["stopped"] else ""))
        self._update_status(tl("一括照合: {msg}   ({0})", core.NET.text(), msg=msg))
        messagebox.showinfo(tl("一括照合"), f"{msg}\n\n{core.NET.text()}")

    def _batch_failed(self, exc):
        self._refresh_saved()
        self._update_status(tl("一括照合を中断しました"))
        messagebox.showerror(tl("一括照合"), tl("通信エラーが続いたため中断しました。ここまでの結果は保存されています。\n\n{exc}", exc=exc))

    def on_view_dblclick(self):
        if self.cur_train:
            self.var_train.set(self.cur_train)
            self.on_search()

    def on_leg_dblclick(self):
        sel = self.tv.selection()
        if not sel:
            return
        no = str(self.tv.item(sel[0])["values"][1])
        if no and not no.startswith("("):
            self._show_train(no, switch=True)

    def on_train_history(self):
        no = self.cur_train
        if not no:
            return
        self._update_status(tl("{no} の充当履歴を取得中…", no=no))
        self._run(lambda: self.api.train(no), self._show_train_history)

    def _show_train_history(self, rows):
        self.tv8.delete(*self.tv8.get_children())
        for r in reversed(rows[-15:]):
            self.tv8.insert("", "end", values=(r["date"].strftime("%m-%d %H:%M"), r["emu"]))
        self._update_status(tl("{0} の充当履歴を表示しました(直近{1}日)。", self.cur_train, min(15, len(rows))))

    # ------------------------------------------------------------ 駅の設定
    def _refresh_boards(self):
        self._tl_dirty = True
        sel = self.tv5.selection()
        self.tv5.delete(*self.tv5.get_children())
        for r in self.boards.stations():
            self.tv5.insert("", "end", iid=r["kid"], values=(
                ("✓" if r["enabled"] else "") if r["loaded"] else "", r["name"],
                tl("取得済み") if r["loaded"] else tl("未取得"), r["count"] or "", r["update"], r["kid"]),
                tags=() if r["loaded"] else ("unloaded",))
        for k in sel:
            if self.tv5.exists(k):
                self.tv5.selection_add(k)
        self._refresh_view_stations()
        for fn in list(self._board_listeners):
            try:
                fn()
            except tk.TclError:
                self._board_listeners.remove(fn)

    def _offer_seed_boards(self):
        """この言語で初めて使うとき: 別の言語で使っていた駅の発車表を、この言語で取得し直すか聞く。"""
        kids, self.boards.seed_kids = list(self.boards.seed_kids), []
        if kids and messagebox.askyesno(tl("発車表"), tl("この言語の駅名の発車表がまだありません。これまで使っていた {0} 駅ぶんを取得しますか?(通信します)", len(kids))):
            self._fetch_boards(kids)

    def on_language(self):
        code = next((k for k, v in i18n.LANGS.items() if v == self.var_lang.get()), i18n.LANG)
        if code == i18n.LANG:
            return
        if not messagebox.askyesno(tl("言語"), tl("表示言語を {0} に変えます。アプリを再起動します。よろしいですか?", i18n.LANGS[code])):
            self.var_lang.set(i18n.LANGS[i18n.LANG])
            return
        core.NET.settings.d["lang"] = code
        core.NET.settings.save()
        self.restart()

    def restart(self):
        """保存して、アプリを起動し直す(言語は、起動時に決まるため)。"""
        self.store.flush()
        if core.NET.cache is not None:
            core.NET.cache.db.commit()
        self.destroy()
        args = [sys.executable] + sys.argv
        if os.name == "nt":                                    # Windows の os.execv は、親が先に終わってしまうので、新しく起動して終わる
            subprocess.Popen(args)
            os._exit(0)
        os.execv(sys.executable, args)

    def _fetch_boards(self, kids, force=False):
        def work():
            ok, ng = [], []
            for i, kid in enumerate(kids, 1):
                self.q.put(("msg", tl("発車表を取得中… {i}/{0}  {1}", len(kids), self.boards.known.get(kid, kid[:8]), i=i), None))
                try:
                    self.boards.fetch(kid, force=force)
                    ok.append(kid)
                except core.ApiError as e:
                    ng.append(f"{self.boards.known.get(kid, kid[:8])}: {e}")
                time.sleep(0.3)
            return ok, ng

        def done(res):
            ok, ng = res
            self._refresh_boards()
            self._update_status(tl("発車表を{0}駅取得しました。次の検索・表示から駅名と発時刻に反映されます。", len(ok)))
            if ng:
                messagebox.showwarning(tl("発車表"), tl("取得できなかった駅:\n") + "\n".join(ng))

        self._run(work, done)

    def on_board_fetch(self):
        kids = list(self.tv5.selection())
        if not kids:
            messagebox.showinfo(tl("発車表"), tl("取得する駅を一覧から選んでください(複数選択できます)。"))
            return
        self._fetch_boards(kids)

    def on_board_refresh_all(self):
        self._fetch_boards(list(self.boards.boards) or [core.DEFAULT_KID], force=True)   # 上の「発車表を更新」は、いつも通信する

    def on_board_toggle(self):
        for kid in self.tv5.selection():
            b = self.boards.boards.get(kid)
            if b:
                self.boards.set_enabled(kid, not b.get("enabled", True))
        self._refresh_boards()

    def on_board_search(self):
        kw = simpledialog.askstring(tl("駅名で検索"), tl("駅名(例: 常平)を入力してください。"), parent=self)
        if not kw or not kw.strip():
            return
        self._update_status(tl("「{0}」を検索中…", kw.strip()))
        self._run(lambda: core.search_stations(kw), lambda res: self._search_done(kw.strip(), res))

    def _search_done(self, kw, res):
        if not res:
            self._update_status(tl("見つかりませんでした"))
            messagebox.showinfo(tl("駅名で検索"), tl("「{kw}」に当てはまる駅が見つかりません。", kw=kw))
            return
        win = tk.Toplevel(self)
        win.title(tl("検索結果: {kw}", kw=kw))
        win.transient(self)
        lb = tk.Listbox(win, selectmode="extended", width=48, height=min(12, len(res)))
        for r in res:
            lb.insert("end", f"{r['name']}    {r['kid'][:8]}…")
        lb.pack(padx=8, pady=8)

        def add():
            picked = [res[i] for i in lb.curselection()]
            win.destroy()
            for r in picked:
                self.boards.known[r["kid"]] = r["name"]
            if picked:
                self._fetch_boards([r["kid"] for r in picked])

        ttk.Button(win, text=tl("追加して取得"), command=add).pack(pady=(0, 8))
        self._update_status(tl("{0}件見つかりました。追加する駅を選んでください。", len(res)))

    def on_board_add(self):
        text = simpledialog.askstring(tl("発車表を追加"), tl("駅ID(32桁の英数字)、または発車表のURLを貼り付けてください。"),
                                      parent=self)
        if not text:
            return
        kid = core.BoardSet.parse_kid(text)
        if not kid:
            messagebox.showerror(tl("発車表"), tl("32桁の駅IDが見つかりません。"))
            return
        self.boards.known.setdefault(kid, kid[:8])
        self._fetch_boards([kid])

    def on_board_remove(self):
        kids = [k for k in self.tv5.selection() if k in self.boards.boards]
        if kids and messagebox.askyesno(tl("発車表"), tl("{0}駅の取得済み発車表を削除しますか?(駅の一覧には残ります)", len(kids))):
            for k in kids:
                self.boards.remove(k)
            self._refresh_boards()

    # ------------------------------------------------------------ Excel
    def on_export(self):
        """Excelに出力する。重い処理は別のプロセスで動かすので、出力中も、画面を操作できる。出力中にもう一度押すと、中止する。"""
        if self._excel_job:
            self._excel_job.cancel()
            return
        if not self.store.d["diagrams"]:
            messagebox.showinfo(tl("Excel出力"), tl("保存済みの運用がありません。先に検索して保存してください。"))
            return
        path = filedialog.asksaveasfilename(title=tl("Excelに出力"), defaultextension=".xlsx",
                                            initialfile="china_emu_diagrams.xlsx",
                                            filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        cache = core.NET.cache
        cache_path = cache.path if cache is not None and cache.path != ":memory:" else None
        if cache is not None:
            cache.db.commit()
        try:
            self._excel_job = emu_excel.ExcelJob(self.store, self.boards, path, cache_path)      # 日数は設定(0 = すべて)
        except Exception as e:  # noqa: BLE001
            messagebox.showerror(tl("Excel出力"), str(e))
            return
        self.btn_excel.config(text=tl("Excel出力を中止"))
        self._update_status(tl("Excelに出力中…(画面は、そのまま操作できます)"))
        self.after(200, self._excel_poll)

    def _excel_poll(self):
        job = self._excel_job
        if job is None:
            return
        try:
            res = job.poll()
        except Exception as e:  # noqa: BLE001           # 結果の確認に失敗しても、画面が「出力中」のまま止まらないようにする
            job.cancel()
            res = (False, "error", str(e))
        if res is None:
            self._update_status(tl("Excelに出力中… {sec}秒(画面は、そのまま操作できます)", sec=job.seconds))
            self.after(300, self._excel_poll)
            return
        self._excel_job = None
        self.btn_excel.config(text=tl("Excelに出力…"))
        ok, kind, msg = res
        if ok:
            self._update_status(tl("出力しました: {path}", path=msg))
        elif kind == "cancelled":
            self._update_status(tl("Excelの出力を中止しました"))
        elif kind == "openpyxl":
            self._update_status(tl("Excel出力に失敗しました"))
            messagebox.showerror(tl("Excel出力"), tl("openpyxl が必要です。\n\n  pip install openpyxl\n\nを実行してください。"))
        else:
            self._update_status(tl("Excel出力に失敗しました"))
            if kind == "locked":
                msg = tl("出力先のファイルに書き込めません。Excelで開いていないか確認してください。\n{msg}", msg=msg)
            messagebox.showerror(tl("Excel出力"), msg)


if __name__ == "__main__":
    App().mainloop()
