"""emu_gui.py ― 列車番号から運用を検索・保存・Excel出力するGUI
起動: python emu_gui.py   (Excel出力には  pip install openpyxl  が必要)
"""
import copy
import os
import queue
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

import emu_core_optimized as core

APP_DIR = os.path.dirname(os.path.abspath(__file__))
STORE_PATH = os.path.join(APP_DIR, "emu_data.json")
BOARDS_PATH = os.path.join(APP_DIR, "boards.json")
LEGACY_BOARD_PATH = os.path.join(APP_DIR, "departure_board.json")   # 旧版
CACHE_PATH = os.path.join(APP_DIR, "http_cache.sqlite")               # URLから取得した情報と、車両・列車の記録(すべて保存)
SETTINGS_PATH = os.path.join(APP_DIR, "settings.json")                # 取得間隔などの設定


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("中国EMU 運用検索")
        self.geometry("1150x740")
        self.minsize(950, 580)
        self.store = core.Store(STORE_PATH)
        self.boards = core.BoardSet.load(BOARDS_PATH, LEGACY_BOARD_PATH)
        core.NET.configure(CACHE_PATH, SETTINGS_PATH)       # 保存先(取得した情報)と、取得間隔の設定
        self.api = core.Api(records=core.NET.cache)
        self._net_txt = ""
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
        self._update_status("準備完了。列車番号を入れて検索してください。" if loaded else
                            "発車表が未取得です。「駅の設定」タブで駅を選んで取得すると、駅名と発時刻が入り、「発車表」タブで見られます。")
        self.after(100, self._poll)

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
        ttk.Label(top, text="列車番号").pack(side="left")
        self.var_train = tk.StringVar()
        ent = ttk.Entry(top, textvariable=self.var_train, width=12)
        ent.pack(side="left", padx=4)
        ent.bind("<Return>", lambda e: self.on_search())
        ent.focus_set()
        self.btn_search = ttk.Button(top, text="検索", command=self.on_search)
        self.btn_search.pack(side="left", padx=2)
        ttk.Label(top, text="調べる日数").pack(side="left", padx=(14, 2))
        self.var_days = tk.IntVar(value=10)
        ttk.Spinbox(top, from_=1, to=30, textvariable=self.var_days, width=4).pack(side="left")
        self.var_offline = tk.BooleanVar(value=True)
        ttk.Checkbutton(top, text="保存済みを優先", variable=self.var_offline).pack(side="left", padx=14)
        self.btn_board = ttk.Button(top, text="発車表を更新", command=self.on_board_refresh_all)
        self.btn_board.pack(side="right")

        self.lbl_summary = ttk.Label(self, text="", padding=(10, 2), font=("", 11, "bold"))
        self.lbl_summary.pack(fill="x")

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=8, pady=4)
        self.nb = nb

        # --- 運用一覧
        f1 = ttk.Frame(nb)
        nb.add(f1, text="運用一覧")
        self.tv = self._tree(f1, ("no", "train", "from", "dep", "to", "rec", "n", "state"), [
            ("no", "順", 40, "e"), ("train", "列車番号", 100, "center"), ("from", "発駅", 90, "center"),
            ("dep", "発時刻", 70, "center"), ("to", "着駅", 90, "center"), ("rec", "到着(記録)", 90, "center"),
            ("n", "確認", 70, "center"), ("state", "状態", 190, "w")], selectmode="browse")
        self.tv.tag_configure("gap", background="#FFF2CC")
        self.tv.tag_configure("est", background="#FCE4D6")
        self.tv.bind("<Double-1>", lambda e: self.on_leg_dblclick())

        # --- 充当車両(日別)
        f2 = ttk.Frame(nb)
        nb.add(f2, text="充当車両(日別)")
        self.tv2 = self._tree(f2, ("day", "emu", "match", "memo", "cnt", "seq"), [
            ("day", "運用日", 90, "center"), ("emu", "車両", 110, "center"), ("match", "一致", 60, "center"),
            ("memo", "備考", 130, "w"), ("cnt", "本数", 50, "center"), ("seq", "その日の列車 (ダブルクリックで車両履歴)", 600, "w")])
        self.tv2.tag_configure("partial", foreground="#B45F06")
        self.tv2.tag_configure("none", foreground="#808080")
        self.tv2.bind("<Double-1>", lambda e: self.on_day_dblclick())

        # --- 車両履歴
        f4 = ttk.Frame(nb)
        nb.add(f4, text="車両履歴")
        bar = ttk.Frame(f4)
        bar.pack(fill="x", pady=4)
        ttk.Label(bar, text="車両").pack(side="left", padx=(4, 2))
        self.var_emu = tk.StringVar()
        e2 = ttk.Entry(bar, textvariable=self.var_emu, width=16)
        e2.pack(side="left")
        e2.bind("<Return>", lambda e: self.on_vehicle())
        self.btn_veh = ttk.Button(bar, text="履歴を取得", command=self.on_vehicle)
        self.btn_veh.pack(side="left", padx=4)
        self.btn_veh_save = ttk.Button(bar, text="この車両の記録を保存", command=self.on_vehicle_save, state="disabled")
        self.btn_veh_save.pack(side="left")
        ttk.Button(bar, text="ノート…", command=lambda: self._note_open("vehicle", core.emu_label(self.var_emu.get()))).pack(side="left", padx=4)
        ttk.Label(bar, text="例: CRH1A-1015 / ダブルクリック: 運用を表示・未保存なら検索").pack(side="left", padx=10)
        body4 = ttk.Frame(f4)
        body4.pack(fill="both", expand=True)
        self.tv4 = self._tree(body4, ("day", "label", "state", "cnt", "first", "last", "seq"), [
            ("day", "運用日", 90, "center"), ("label", "運用", 90, "center"), ("state", "状態", 100, "w"),
            ("cnt", "本数", 50, "center"), ("first", "最初", 60, "center"), ("last", "最後", 60, "center"),
            ("seq", "列車の並び", 620, "w")], selectmode="browse")
        self.tv4.tag_configure("unknown", foreground="#B45F06")
        self.tv4.tag_configure("none", foreground="#808080")
        self.tv4.bind("<Double-1>", lambda e: self.on_veh_dblclick())

        # --- 保存済み
        f3 = ttk.Frame(nb)
        nb.add(f3, text="保存済み")
        bar3 = ttk.Frame(f3)
        bar3.pack(side="bottom", fill="x", pady=4)
        ttk.Button(bar3, text="開く", command=self.on_open_saved).pack(side="left", padx=4)
        ttk.Button(bar3, text="削除", command=self.on_delete_saved).pack(side="left")
        ttk.Button(bar3, text="ノート・連携…", command=self.on_saved_note).pack(side="left", padx=10)
        self.tv3 = self._tree(f3, ("name", "cnt", "m", "upd", "link", "seq"), [
            ("name", "運用", 100, "w"), ("cnt", "本数", 45, "center"), ("m", "日数", 45, "center"),
            ("upd", "更新", 120, "center"), ("link", "入庫・翌日・ノート(手動で決めたもの)", 300, "w"),
            ("seq", "列車", 500, "w")], selectmode="browse")
        self.tv3.bind("<Double-1>", lambda e: self.on_open_saved())

        # --- 発車表(表示)
        f6 = ttk.Frame(nb)
        nb.add(f6, text="発車表")
        bar6 = ttk.Frame(f6)
        bar6.pack(fill="x", pady=(4, 0))
        self.var_vst, self.var_vdir = tk.StringVar(), tk.StringVar(value="すべて")
        self.var_vsvc, self.var_vq, self.var_vtime = tk.StringVar(value="すべて"), tk.StringVar(), tk.StringVar()
        self.var_vchk = tk.StringVar(value="すべて")
        self.var_vline = tk.StringVar(value="(すべて)")
        ttk.Label(bar6, text="路線").pack(side="left", padx=(4, 2))
        self.cb_vline = ttk.Combobox(bar6, textvariable=self.var_vline, state="readonly", width=14, values=["(すべて)"])
        self.cb_vline.pack(side="left")
        self.cb_vline.bind("<<ComboboxSelected>>", lambda e: self._refresh_view_stations())
        ttk.Label(bar6, text="駅").pack(side="left", padx=(10, 2))
        self.cb_vst = ttk.Combobox(bar6, textvariable=self.var_vst, state="readonly", width=10)
        self.cb_vst.pack(side="left")
        ttk.Label(bar6, text="発着").pack(side="left", padx=(10, 2))
        cb_dir = ttk.Combobox(bar6, textvariable=self.var_vdir, state="readonly", width=9,
                              values=["すべて", "発", "着", "当駅始発", "当駅終着", "途中停車"])
        cb_dir.pack(side="left")
        ttk.Label(bar6, text="種別").pack(side="left", padx=(10, 2))
        self.cb_vsvc = ttk.Combobox(bar6, textvariable=self.var_vsvc, state="readonly", width=6, values=["すべて"])
        self.cb_vsvc.pack(side="left")
        ttk.Label(bar6, text="照合").pack(side="left", padx=(10, 2))
        cb_chk = ttk.Combobox(bar6, textvariable=self.var_vchk, state="readonly", width=8,
                              values=["すべて", "未照合", "照合済", "記録なし"])
        cb_chk.pack(side="left")
        ttk.Label(bar6, text="時刻から").pack(side="left", padx=(10, 2))
        e_t = ttk.Entry(bar6, textvariable=self.var_vtime, width=6)
        e_t.pack(side="left")
        ttk.Label(bar6, text="検索").pack(side="left", padx=(10, 2))
        e_q = ttk.Entry(bar6, textvariable=self.var_vq, width=14)
        e_q.pack(side="left")
        for cb in (self.cb_vst, cb_dir, self.cb_vsvc, cb_chk):
            cb.bind("<<ComboboxSelected>>", lambda e: self._refresh_view())
        for en in (e_t, e_q):
            en.bind("<KeyRelease>", lambda e: self._refresh_view())
        bar6b = ttk.Frame(f6)
        bar6b.pack(fill="x", pady=(2, 4))
        self.btn_batch = ttk.Button(bar6b, text="表示中の列車を一括照合(自動保存)", command=self.on_batch)
        self.btn_batch.pack(side="left", padx=4)
        self.btn_cancel = ttk.Button(bar6b, text="中止", command=self.on_cancel, state="disabled")
        self.btn_cancel.pack(side="left")
        ttk.Button(bar6b, text="路線から選択…", command=self.open_line_dialog).pack(side="left", padx=(10, 0))
        self.var_skip = tk.BooleanVar(value=True)
        ttk.Checkbutton(bar6b, text="照合済み・記録なしは飛ばす", variable=self.var_skip).pack(side="left", padx=10)
        self.lbl_vcount = ttk.Label(bar6b, text="")
        self.lbl_vcount.pack(side="left", padx=10)
        pane = ttk.PanedWindow(f6, orient="vertical")
        pane.pack(fill="both", expand=True)
        top6 = ttk.Frame(pane)
        pane.add(top6, weight=3)
        self.tv6 = self._tree(top6, ("arr", "dep", "train", "svc", "from", "to", "role", "dg", "chk", "today"), [
            ("arr", "着", 65, "center"), ("dep", "発", 65, "center"), ("train", "列車番号", 80, "center"),
            ("svc", "種別", 70, "center"), ("from", "始発", 80, "center"), ("to", "終着", 80, "center"),
            ("role", "区分", 70, "center"), ("dg", "運用(保存済み)", 100, "center"), ("chk", "照合", 100, "w"),
            ("today", "本日の充当", 200, "w")], selectmode="browse")
        self.tv6.tag_configure("bad", background="#F4CCCC")
        self.tv6.tag_configure("part", background="#FFF2CC")
        self.tv6.bind("<<TreeviewSelect>>", lambda e: self._on_view_select())
        self.tv6.bind("<Double-1>", lambda e: self.on_view_dblclick())
        bot6 = ttk.Frame(pane)
        pane.add(bot6, weight=2)
        head6 = ttk.Frame(bot6)
        head6.pack(fill="x", pady=2)
        self.lbl_detail = ttk.Label(head6, text="列車を選ぶと、停車駅と運用が出ます(ダブルクリックで運用を検索)。",
                                    font=("", 10, "bold"), wraplength=1080, justify="left")
        self.lbl_detail.pack(side="top", anchor="w", padx=4)
        brow = ttk.Frame(head6)
        brow.pack(side="top", anchor="w", padx=2, pady=2)
        ttk.Button(brow, text="この列車の運用を検索", command=self.on_view_dblclick).pack(side="left", padx=2)
        ttk.Button(brow, text="充当履歴を取得", command=self.on_train_history).pack(side="left", padx=2)
        ttk.Button(brow, text="停車駅を再取得", command=self.on_route_refresh).pack(side="left", padx=2)
        ttk.Button(brow, text="経由路線を推測", command=self.on_infer_lines).pack(side="left", padx=2)
        ttk.Button(brow, text="ノート…", command=lambda: self._note_open("train", self.cur_train or "")).pack(side="left", padx=2)
        self.lbl_lines = ttk.Label(head6, text="", wraplength=1080, justify="left", foreground="#1a5fb4")
        self.lbl_lines.pack(side="top", anchor="w", padx=4)
        mid6 = ttk.Frame(bot6)
        mid6.pack(fill="both", expand=True)
        lf = ttk.Frame(mid6)
        lf.pack(side="left", fill="both", expand=True)
        self.tv7 = self._tree(lf, ("no", "station", "arr", "dep", "stay", "travel", "role"), [
            ("no", "#", 30, "e"), ("station", "停車駅", 170, "w"), ("arr", "着", 80, "center"), ("dep", "発", 80, "center"),
            ("stay", "停車", 55, "center"), ("travel", "所要", 60, "center"), ("role", "", 50, "center")])
        rf = ttk.Frame(mid6)
        rf.pack(side="left", fill="y", padx=(8, 0))
        self.tv8 = self._tree(rf, ("day", "emu"), [("day", "充当(新しい順)", 110, "center"), ("emu", "車両", 110, "center")])

        # --- 本日の充当
        f9 = ttk.Frame(nb)
        nb.add(f9, text="本日の充当")
        bar9 = ttk.Frame(f9)
        bar9.pack(fill="x", pady=4)
        self.btn_today = ttk.Button(bar9, text="本日の充当を更新(保存済みの全運用)", command=self.on_today_refresh)
        self.btn_today.pack(side="left", padx=4)
        self.btn_cancel2 = ttk.Button(bar9, text="中止", command=self.on_cancel, state="disabled")
        self.btn_cancel2.pack(side="left")
        self.lbl_today = ttk.Label(bar9, text="運用に今日すでに充当記録のある列車があれば、同じ運用の他の列車の車両を推定します。")
        self.lbl_today.pack(side="left", padx=10)
        pan9 = ttk.PanedWindow(f9, orient="vertical")
        pan9.pack(fill="both", expand=True)
        top9 = ttk.Frame(pan9)
        pan9.add(top9, weight=3)
        self.tv9 = self._tree(top9, ("name", "emu", "state", "done", "evi", "next", "stable", "nxt"), [
            ("name", "運用", 90, "w"), ("emu", "車両(今日)", 110, "center"), ("state", "状態", 80, "center"),
            ("done", "走行済み", 65, "center"), ("evi", "根拠(記録のある列車)", 300, "w"), ("next", "次の列車", 110, "center"),
            ("stable", "入庫駅", 70, "center"), ("nxt", "翌日の運用", 150, "center")], selectmode="browse")
        self.tv9.tag_configure("bad", background="#F4CCCC")
        self.tv9.tag_configure("none", foreground="#808080")
        self.tv9.bind("<Double-1>", lambda e: self.on_today_dblclick())
        bot9 = ttk.Frame(pan9)
        pan9.add(bot9, weight=1)
        ttk.Label(bot9, text="明日の充当(予想): 今日の運用の車両が、日をまたぐ連携で明日入る運用", font=("", 10, "bold")).pack(anchor="w", padx=4)
        fr9 = ttk.Frame(bot9)
        fr9.pack(fill="both", expand=True)
        self.tv9b = self._tree(fr9, ("name", "emu", "src"), [
            ("name", "明日の運用", 130, "w"), ("emu", "車両(予想)", 130, "center"), ("src", "もとの運用(今日)", 300, "w")])
        self.tv9b.tag_configure("bad", background="#F4CCCC")

        # --- ノート・連携
        f10 = ttk.Frame(nb)
        self.f10 = f10
        nb.add(f10, text="ノート・連携")
        pan10 = ttk.PanedWindow(f10, orient="horizontal")
        pan10.pack(fill="both", expand=True)
        left10 = ttk.Frame(pan10)
        pan10.add(left10, weight=3)
        self.tv10 = self._tree(left10, ("kind", "target", "start", "stable", "nxt", "note"), [
            ("kind", "種類", 45, "center"), ("target", "対象", 90, "w"), ("start", "出庫駅", 65, "center"),
            ("stable", "入庫駅", 65, "center"), ("nxt", "翌日の運用", 120, "center"), ("note", "ノート", 220, "w")],
            selectmode="browse")
        self.tv10.bind("<<TreeviewSelect>>", lambda e: self._note_pick())
        right10 = ttk.Frame(pan10, padding=8)
        pan10.add(right10, weight=2)
        self._note_target = None
        self._note_busy = False
        self._nd = {}
        self.lbl_nt = ttk.Label(right10, text="左の一覧から選ぶか、下で対象を指定して「開く」を押してください。", font=("", 10, "bold"), wraplength=330)
        self.lbl_nt.pack(anchor="w")
        sel10 = ttk.Frame(right10)
        sel10.pack(fill="x", pady=6)
        self.cb_nkind = ttk.Combobox(sel10, values=["運用", "列車", "車両"], state="readonly", width=6)
        self.cb_nkind.set("運用")
        self.cb_nkind.pack(side="left")
        self.var_nid = tk.StringVar()
        ttk.Entry(sel10, textvariable=self.var_nid, width=22).pack(side="left", padx=4)
        ttk.Button(sel10, text="開く", command=self._note_open_typed).pack(side="left")
        self.fr_link = ttk.LabelFrame(right10, text="日をまたぐ連携(運用)", padding=6)
        self.fr_link.pack(fill="x", pady=4)
        self.var_nstable, self.var_nnext = tk.StringVar(), tk.StringVar()
        ttk.Label(self.fr_link, text="入庫駅").grid(row=0, column=0, sticky="w")
        ttk.Entry(self.fr_link, textvariable=self.var_nstable, width=18).grid(row=0, column=1, sticky="w", padx=4)
        self.lbl_nauto = ttk.Label(self.fr_link, text="", foreground="#555555")
        self.lbl_nauto.grid(row=0, column=2, sticky="w")
        ttk.Label(self.fr_link, text="翌日の運用").grid(row=1, column=0, sticky="w", pady=4)
        self.cb_nnext = ttk.Combobox(self.fr_link, textvariable=self.var_nnext, width=18)
        self.cb_nnext.grid(row=1, column=1, columnspan=2, sticky="w", padx=4)
        self.lbl_nstats = ttk.Label(self.fr_link, text="", wraplength=330, justify="left", foreground="#1a5fb4")
        self.lbl_nstats.grid(row=2, column=0, columnspan=3, sticky="w")
        ttk.Label(right10, text="ノート").pack(anchor="w", pady=(8, 0))
        self.txt_note = tk.Text(right10, height=9, width=36, wrap="word", font=("", 10))
        self.txt_note.pack(fill="both", expand=True)
        bar10 = ttk.Frame(right10)
        bar10.pack(fill="x", pady=6)
        ttk.Button(bar10, text="保存", command=self._note_save).pack(side="left")
        ttk.Button(bar10, text="ノートと連携を消す", command=self._note_clear).pack(side="left", padx=6)

        # --- 駅の設定
        f5 = ttk.Frame(nb)
        nb.add(f5, text="駅の設定")
        bar5 = ttk.Frame(f5)
        bar5.pack(side="bottom", fill="x", pady=4)
        for t, cmd in [("選択した駅を取得/更新", self.on_board_fetch), ("使用 ON/OFF", self.on_board_toggle),
                       ("路線から駅を選ぶ…", self.open_line_dialog), ("駅名で検索して追加…", self.on_board_search),
                       ("駅IDまたはURLで追加…", self.on_board_add),
                       ("取得済みを削除", self.on_board_remove)]:
            ttk.Button(bar5, text=t, command=cmd).pack(side="left", padx=4)
        ttk.Label(bar5, text="駅は取得した発車表の行先から増えます").pack(side="left", padx=8)
        self.tv5 = self._tree(f5, ("use", "name", "state", "cnt", "upd", "kid"), [
            ("use", "使用", 50, "center"), ("name", "駅名", 150, "w"), ("state", "状態", 90, "center"),
            ("cnt", "本数", 60, "center"), ("upd", "更新", 90, "center"), ("kid", "駅ID", 300, "w")], selectmode="extended")
        self.tv5.tag_configure("unloaded", foreground="#808080")

        bottom = ttk.Frame(self, padding=8)
        bottom.pack(fill="x")
        self.btn_save = ttk.Button(bottom, text="この運用を保存", command=self.on_save, state="disabled")
        self.btn_save.pack(side="left")
        ttk.Button(bottom, text="Excelに出力…", command=self.on_export).pack(side="left", padx=8)
        ttk.Button(bottom, text="取得間隔・保存データ…", command=self.open_settings).pack(side="left")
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
                        self._update_status("エラー")
                        messagebox.showerror("エラー", str(a))
                else:
                    b(a)
                if self._view_dirty:
                    self._view_dirty = False
                    self._refresh_view()
        except queue.Empty:
            pass
        self.after(100, self._poll)

    # ------------------------------------------------------------ 検索
    def on_search(self):
        no = self.var_train.get().strip().upper()
        if not no:
            return
        self.var_train.set(no)
        if self.var_offline.get():
            d = self.store.find_by_train(no)
            if d:
                self._show_saved(d, "保存済みから表示しました(最新を取得するには「保存済みを優先」を外して検索)")
                return
        ci = self.store.check_info(no)
        if ci and ci.get("status") in ("novehicle", "notrain"):
            detail = "\n".join((ci.get("detail") or [])[:5])
            if not messagebox.askyesno("再取得の確認", f"{no} は {ci.get('at', '')} に照合済みで、結果は「{core.check_text(ci)}」でした。\n"
                                                      f"{detail}\n\nもう一度取得しますか?"):
                self._update_status(f"{no}: {core.check_text(ci)}(取得しませんでした)")
                return
        try:
            days = max(1, min(30, int(self.var_days.get())))
        except (tk.TclError, ValueError):
            days = 10
        self._update_status("取得中…")
        self._run(lambda: core.build_diagram(self.api, no, days, self.boards,
                                             progress=lambda s: self.q.put(("msg", s, None))),
                  self._show_result, on_error=lambda e: self._search_failed(e, no))

    def _search_failed(self, exc, no):
        self._update_status("エラー")
        if isinstance(exc, (core.NoVehicleRecord, core.NotFound)) and self.store.record_failure(no, exc):
            self._refresh_view()
            detail = "\n".join((getattr(exc, "detail", None) or [str(exc)])[:5])
            messagebox.showinfo("照合結果", f"{no}: {core.check_text(self.store.check_info(no))}\n{detail}\n\n"
                                          "発車表の「照合」列に記録しました。次に取得するときは、先に確認が出ます。")
        else:
            messagebox.showerror("エラー", str(exc))

    def _show_result(self, res):
        self.result = res
        self._fill_legs(res["legs"], res["m"])
        self.tv2.delete(*self.tv2.get_children())
        for d in sorted(res["days"], key=lambda x: x["day"], reverse=True):
            memo = "・".join(x for x, f in [("取得範囲の端", d["edge"]), ("進行中", d["progress"])] if f)
            if d["match"] < 0.8 and not memo:
                memo = "一部のみ記録"
            self.tv2.insert("", "end", values=(d["day"], d["emu"], f"{int(d['match'] * 100)}%", memo,
                                               len(d["trains"]), " → ".join(d["trains"])),
                            tags=("partial",) if d["partial"] else ())
        for sd in res.get("skipped_detail", []):
            self.tv2.insert("", "end", values=(sd["day"], sd["emu"], "", sd["reason"], 0, "(この日は使えませんでした)"),
                            tags=("none",))
        gaps = sum(1 for l in res["legs"] if l["kind"] == "gap")
        ests = sum(1 for l in res["legs"] if l["kind"] == "est")
        sk = f" / 使えなかった日 {len(res['skipped'])}(車両履歴の範囲外など)" if res["skipped"] else ""
        self.lbl_summary.config(text=f"{res['name']}  ―  {len(res['legs']) - gaps}本 / {res['m']}日分  "
                                     f"(推定 {ests}・欠落? {gaps}){sk}")
        self.btn_save.config(state="normal")
        self.nb.select(0)
        self._update_status("検索しました。内容を確認して「この運用を保存」を押してください。")

    def _fill_legs(self, legs, m):
        self.tv.delete(*self.tv.get_children())
        i = 0
        for lg in legs:
            if lg["kind"] == "gap":
                self.tv.insert("", "end", values=("", "(欠落?)", lg.get("from", ""), "", lg.get("to", ""), "", "",
                                                  "前の列車の着駅と次の列車の発駅が違います"), tags=("gap",))
                continue
            i += 1
            state = "推定(1日だけ)" if lg["kind"] == "est" else ""
            if lg.get("arr") and lg["arr"] != lg["rec"]:
                state = (state + " " if state else "") + f"時刻表の着 {lg['arr']}"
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
                "保存", f"よく似た運用『{sim}運用』が保存済みです。\n\n"
                        "はい: 上書き更新する\nいいえ: 別の運用として保存する\nキャンセル: 保存しない")
            if ans is None:
                return
            rid = sim if ans else None
        did = self.store.save(res, rid)
        self._refresh_saved()
        self._update_status(f"保存しました: {did}運用  (保存済み {len(self.store.d['diagrams'])}件)")

    def _refresh_saved(self):
        self.tv3.delete(*self.tv3.get_children())
        with self.store.lock:
            for did, d in sorted(self.store.d["diagrams"].items()):
                trains = [l["train"] for l in d["legs"] if l["kind"] != "gap"]
                lk, nt = self.store.d["links"].get(did) or {}, self.store.d["notes"].get(f"diagram:{did}")
                link = " ".join(x for x in (f"入庫 {lk['stable']}" if lk.get("stable") else "",
                                            f"→ 翌日 {lk['next']}" if lk.get("next") else "",
                                            ("ノート: " + nt["text"].replace("\n", " / ")[:30]) if nt else "") if x)
                self.tv3.insert("", "end", iid=did, values=(d["name"], len(trains), d.get("m", ""), d.get("updated", ""),
                                                            link, " → ".join(trains)))
        self._refresh_view()                      # 発車表の「運用」列も更新
        self._refresh_notes_tab()

    def _selected_saved(self):
        sel = self.tv3.selection()
        return self.store.d["diagrams"].get(sel[0]) if sel else None

    def on_open_saved(self):
        d = self._selected_saved()
        if d:
            self._show_saved(d, "保存済みの運用を表示しています。")

    def _show_saved(self, d, msg):
        self.result = None
        self.btn_save.config(state="disabled")
        legs = core.fill_stations(copy.deepcopy(d["legs"]), self.boards)   # 最新の発着表で駅を埋め、欠落(?)を判定し直す
        self._fill_legs(legs, d.get("m", 0))
        self.tv2.delete(*self.tv2.get_children())
        with self.store.lock:
            for key, ch in sorted(self.store.d["chains"].items(), key=lambda kv: kv[1]["day"], reverse=True):
                label, partial = self.store.resolve(ch)
                if label == d["id"]:
                    self.tv2.insert("", "end", values=(ch["day"], ch["emu"], "", "一部のみ" if partial else "",
                                                       len(ch["trains"]), " → ".join(ch["trains"])),
                                    tags=("partial",) if partial else ())
        n = sum(1 for l in d["legs"] if l["kind"] != "gap")
        self.lbl_summary.config(text=f"{d['name']}  ―  {n}本 / {d.get('m', '?')}日分  (保存: {d.get('updated', '')})")
        self.nb.select(0)
        self._update_status(msg)

    def on_delete_saved(self):
        d = self._selected_saved()
        if d and messagebox.askyesno("削除", f"『{d['name']}』を削除しますか?\n(車両×日の記録は残ります)"):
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
        self._update_status(f"{emu} の履歴を取得中…")
        self._run(lambda: core.vehicle_history(self.api, emu, self.store), self._show_vehicle)

    def _show_vehicle(self, v):
        self.veh = v
        self.veh_rows = v["rows"]
        self.tv4.delete(*self.tv4.get_children())
        for i, r in enumerate(self.veh_rows):
            tag = ("none",) if r["label"] in ("記録なし", "未取得") else (() if r["known"] else ("unknown",))
            self.tv4.insert("", "end", iid=str(i), values=(
                r["day"], r["label"], r["state"], len(r["trains"]), r["first"], r["last"], " → ".join(r["trains"])),
                tags=tag)
        used = sum(1 for r in self.veh_rows if r["trains"])
        vn = self.store.get_note("vehicle", v["emu"])
        self.lbl_summary.config(text=f"{v['emu']}  ―  {used}日分の運用(取得できた範囲)"
                                     + (f"   ノート: {vn['text'].replace(chr(10), ' / ')[:60]}" if vn else ""))
        self.btn_veh_save.config(state="normal")
        self.nb.select(2)
        self._update_status("橙色の運用は未保存です。ダブルクリックでその日の始発列車を検索します。")

    def on_vehicle_save(self):
        if not self.veh:
            return
        self.store.add_chains(self.veh["chains"], self.veh["windows"])
        self._update_status(f"{self.veh['emu']} の{len(self.veh['chains'])}日分の記録を保存しました(Excelの車両運用に出ます)。")

    def on_veh_dblclick(self):
        sel = self.tv4.selection()
        if not sel:
            return
        r = self.veh_rows[int(sel[0])]
        if not r["trains"]:
            return
        if r["known"] and r["label"] in self.store.d["diagrams"]:
            self._show_saved(self.store.d["diagrams"][r["label"]], f"{r['day']} の運用を表示しています。")
        else:
            self.var_train.set(r["trains"][0])
            self.var_offline.set(False)
            self.on_search()

    # ------------------------------------------------------------ 発車表(表示)・列車の詳細
    def _line_names(self):
        with self.store.lock:
            return sorted({r.get("name") or eid[:8] for eid, r in self.store.d["rails"].items()})

    def _refresh_view_stations(self):
        """発車表の駅の選択肢。路線を選んでいれば、その路線の取得済みの駅だけを、路線の順に出す。"""
        lines = self._line_names()
        self.cb_vline["values"] = ["(すべて)"] + lines
        if self.var_vline.get() not in ["(すべて)"] + lines:
            self.var_vline.set("(すべて)")
        names = [r["name"] for r in self.boards.stations() if r["loaded"]]
        ln = self.var_vline.get()
        if ln != "(すべて)":
            with self.store.lock:
                kids = next(([x["kid"] for x in r["stations"] if x["kid"]] for eid, r in self.store.d["rails"].items()
                             if (r.get("name") or eid[:8]) == ln), [])
            names = [self.boards.boards[k]["station"] for k in kids if k in self.boards.boards]
        self.cb_vst["values"] = names
        if names and self.var_vst.get() not in names:
            self.var_vst.set("深圳" if "深圳" in names else names[0])
        self._refresh_view()
        if ln != "(すべて)" and not names:
            self.lbl_vcount.config(text=f"路線「{ln}」の取得済みの駅がありません(「路線から選択…」で取得)")

    def _refresh_view(self):
        if self.busy:                      # 一括照合などの最中は、終わってから更新する
            self._view_dirty = True
            return
        self.tv6.delete(*self.tv6.get_children())
        self.view_rows = []
        kid = next((k for k, b in self.boards.boards.items() if b["station"] == self.var_vst.get()), None)
        if not kid:
            self.lbl_vcount.config(text="取得済みの発車表がありません(「駅の設定」タブで取得)")
            return
        rows = self.boards.view(kid)
        self.cb_vsvc["values"] = ["すべて"] + sorted({core.train_type(r["train"]) for r in rows})
        d, svc, chk = self.var_vdir.get(), self.var_vsvc.get(), self.var_vchk.get()
        q, t0 = self.var_vq.get().strip().upper(), self.var_vtime.get().strip()
        n_todo = n_bad = 0
        for r in rows:
            role = r["role"]
            has_dep = role != "当駅終着"
            has_arr = role not in ("当駅始発", "発車")
            if (d == "発" and not has_dep) or (d == "着" and not has_arr):
                continue
            if d in ("当駅始発", "当駅終着", "途中停車") and role != d:
                continue
            if svc != "すべて" and core.train_type(r["train"]) != svc:
                continue
            if t0 and r["time"] < t0:
                continue
            if q and q not in r["train"] and q not in r["from"] and q not in r["to"]:
                continue
            ci = self.store.check_info(r["train"])
            st = ci["status"] if ci else None
            if (chk == "未照合" and ci) or (chk == "照合済" and st != "ok") or \
                    (chk == "記録なし" and st not in ("novehicle", "notrain")):
                continue
            n_todo += 0 if ci else 1
            n_bad += 1 if st in ("novehicle", "notrain") else 0
            tag = ("bad",) if st in ("novehicle", "notrain") else ("part",) if (st == "ok" and ci.get("skipped")) else ()
            dg = self.store.find_by_train(r["train"])
            self.view_rows.append(r)
            self.tv6.insert("", "end", iid=str(len(self.view_rows) - 1), tags=tag, values=(
                "当駅始発" if role == "当駅始発" else r["arr"], "当駅終着" if role == "当駅終着" else r["dep"],
                r["train"], core.train_type_name(r["train"]), r["from"], r["to"], role,
                dg["name"] if dg else "", core.check_text(ci), self._today_text(dg, r["train"])))
        self.lbl_vcount.config(text=f"{len(self.view_rows)}本 / {len(rows)}本  (未照合 {n_todo}・記録なし {n_bad})  "
                                    f"更新 {self.boards.boards[kid]['update']}")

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
            self.nb.select(4)

    def _fill_board_stops(self, no, note="route取得中…"):
        """取得済みの発着表から集めた停車駅(routeが取れるまで、または取れなかったとき)。"""
        self.tv7.delete(*self.tv7.get_children())
        stops = self.boards.stops(no)
        for i, x in enumerate(stops, 1):
            self.tv7.insert("", "end", values=(i, x["station"], x["arr"], x["dep"], "", "", x["role"]))
        self._stop_src = f"停車駅 {len(stops)}(取得済みの発着表から。{note})"
        self._update_detail()

    def _fill_route(self, r):
        self.tv7.delete(*self.tv7.get_children())
        for i, x in enumerate(r["stops"], 1):
            name = x["name"] + (f" ({x['lname']})" if x.get("lname") else "")
            self.tv7.insert("", "end", values=(i, name, x["arr"], x["dep"],
                                               "" if x["stay"] is None else f"{x['stay']}分", x["travel_txt"], x["role"]))
        self._stop_src = f"停車駅 {len(r['stops'])}(route API・{r.get('fetched', '')})"
        self._update_detail()

    def _route_failed(self, no, exc):
        why = "この列車のrouteデータがありません" if isinstance(exc, core.NotFound) else f"routeを取得できませんでした: {exc}"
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
            route = "(取得済みの発車表に載っていません)"
        dg = self.store.find_by_train(no)
        ci = self.store.check_info(no)
        chk = core.check_text(ci)
        if ci and ci.get("status") in ("novehicle", "notrain") and ci.get("detail"):
            chk += f"【{ci['detail'][0]}{' ほか' if len(ci['detail']) > 1 else ''} / {ci.get('at', '')}】"
        today = f"   本日: {self._today_text(dg, no) or '(取得中・未取得)'}" if dg else ""
        short = lambda n: n["text"].replace("\n", " / ")[:40]
        tn, dn = self.store.get_note("train", no), (self.store.get_note("diagram", dg["id"]) if dg else None)
        notes = (f"   ノート(列車): {short(tn)}" if tn else "") + (f"   ノート(運用): {short(dn)}" if dn else "")
        self.lbl_detail.config(text=f"{no}  {core.train_type_name(no)}  {route}   運用: "
                                    f"{dg['name'] if dg else '未保存'}{today}   照合: {chk}   {self._stop_src}{notes}")

    # ------------------------------------------------------------ ノート・連携
    KINDS = {"diagram": "運用", "train": "列車", "vehicle": "車両"}

    def _refresh_notes_tab(self):
        """ノート・連携の一覧。運用は全部(出庫駅・入庫駅・翌日の運用つき)、列車・車両はノートのあるものだけ。"""
        self._nd = core.next_day_map(self.store, self.boards)
        with self.store.lock:
            notes, diagrams = dict(self.store.d["notes"]), sorted(self.store.d["diagrams"].items())
        short = lambda t: t.replace("\n", " / ")[:40]
        self._note_busy = True
        try:
            self.tv10.delete(*self.tv10.get_children())
            for did, d in diagrams:
                m, nt = self._nd.get(did, {}), notes.get(f"diagram:{did}")
                nxt = m.get("next", "") + (f" ({m['source']})" if m.get("next") and m.get("source") else "")
                self.tv10.insert("", "end", iid=f"diagram:{did}", values=(
                    "運用", d["name"], m.get("start", ""), m.get("stable", ""), nxt, short(nt["text"]) if nt else ""))
            for key, rec in sorted(notes.items()):
                kind, _, ident = key.partition(":")
                if kind != "diagram":
                    self.tv10.insert("", "end", iid=key, values=(self.KINDS.get(kind, kind), ident, "", "", "", short(rec["text"])))
            cur = self._note_target
            if cur and self.tv10.exists(f"{cur[0]}:{cur[1]}"):
                self.tv10.selection_set(f"{cur[0]}:{cur[1]}")
        finally:
            self._note_busy = False
        self.cb_nnext["values"] = ["(自動: 実績)"] + [d["name"] for _, d in diagrams]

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
            ident = ident.replace("運用", "")
        if not ident:
            messagebox.showinfo("ノート", "対象(列車番号・車両・運用)を入れてください。")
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
            self.lbl_nauto.config(text=f"自動: 出庫 {m.get('start') or '—'} / 入庫 {m.get('stable_auto') or '—'}")
            st = m.get("stats") or []
            txt = ("翌日の実績: " + "・".join(f"{lab}{'運用' if lab in self.store.d['diagrams'] else ''} {n}回" for lab, n in st)
                   + f"(計{m.get('total', 0)}件)") if st else "翌日の実績: まだありません(車両の記録を保存すると集計されます)"
            cands = core.link_candidates(self.store, self.boards, ident)
            if cands:
                txt += "\n入庫駅から始まる運用: " + "・".join(c + "運用" for c in cands)
            self.lbl_nstats.config(text=txt)
        else:
            self.lbl_nauto.config(text="")
            self.lbl_nstats.config(text="(日をまたぐ連携は、運用のノートで使います)")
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
            self.store.set_link(ident, stable=self.var_nstable.get(), nxt="" if nxt.startswith("(自動") else nxt, flush=False)
        self.store.flush()
        self._refresh_saved()
        self._refresh_today_tab()
        self._set_note_target(kind, ident)
        self._update_status(f"ノート・連携を保存しました: {self.KINDS[kind]} {ident}")

    def _note_clear(self):
        if not self._note_target:
            return
        kind, ident = self._note_target
        if not messagebox.askyesno("ノート", f"{self.KINDS[kind]} {ident} のノートと連携を消しますか?"):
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
            diagrams = sorted(self.store.d["diagrams"].items())
        nd = self._nd or core.next_day_map(self.store, self.boards)
        preds = {}
        for did, d in diagrams:
            m = nd.get(did, {})
            nxt = m.get("next", "") + (f" ({m['source']})" if m.get("next") and m.get("source") else "")
            c = self.today_cache.get(did)
            if not c:
                self.tv9.insert("", "end", iid=did, values=(d["name"], "", "未取得", "", "", "", m.get("stable", ""), nxt), tags=("none",))
                continue
            p = c[1]
            preds[did] = p
            state = ("競合あり" if p["conflict"] else "未走行" if not p["emu"] else
                     "全て走行済み" if not p["next"] else "走行中")
            evi = " ".join(f"{e['train']} {e['time']}" for e in p["evidence"][-4:])
            self.tv9.insert("", "end", iid=did, tags=("bad",) if p["conflict"] else ("none",) if not p["emu"] else (),
                            values=(d["name"], p["emu"] or "—", state, f"{len(p['done'])}/{p['total']}", evi,
                                    f"{p['next']} ({p['next_time']})" if p["next"] else "—", m.get("stable", ""), nxt))
        for b, x in sorted(core.tomorrow_assignments(nd, preds).items()):
            self.tv9b.insert("", "end", tags=("bad",) if x["conflict"] else (), values=(
                self.store.d["diagrams"][b]["name"], x["emu"], f"{x['from']}運用" + ("  【競合あり】" if x["conflict"] else "")))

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
            messagebox.showinfo("本日の充当", "保存済みの運用がありません。先に運用を保存してください。")
            return
        self.api.invalidate("train/")                  # 更新ボタン: 保存データを使わず、今日の記録を取り直す
        self.cancel.clear()
        self._update_status(f"本日の充当を取得中…({len(diagrams)}運用)")

        def work():
            n = 0
            for i, d in enumerate(diagrams, 1):
                if self.cancel.is_set():
                    break
                pred = core.predict_diagram_today(
                    self.api, d, progress=lambda s, i=i: self.q.put(("msg", f"本日の充当 {i}/{len(diagrams)}  {s}", None)),
                    cancel=self.cancel.is_set)
                self.today_cache[d["id"]] = (time.time(), pred)
                n += 1
            return n

        self._run(work, self._today_done, cancellable=True)

    def _today_done(self, n):
        self._refresh_today_tab()
        self._refresh_today_column()
        self._update_detail()
        self.lbl_today.config(text=f"更新: {time.strftime('%H:%M:%S')}  運用日 {core.china_today().isoformat()}")
        self._update_status(f"本日の充当を{n}運用ぶん更新しました。")

    def on_today_dblclick(self):
        sel = self.tv9.selection()
        d = self.store.d["diagrams"].get(sel[0]) if sel else None
        if d:
            self._show_saved(d, "保存済みの運用を表示しています。")

    # ------------------------------------------------------------ 経由路線の推測・路線から駅を選ぶ
    def on_infer_lines(self):
        no = self.cur_train
        if not no:
            return
        self.cancel.clear()
        self._update_status("経由路線を推測中…")

        def work():
            route = core.get_route(no, self.boards, self.store)
            return core.infer_train_lines(route, self.store, progress=lambda s: self.q.put(("msg", s, None)),
                                          cancel=self.cancel.is_set)

        self._run(work, lambda res: self._show_lines(no, res), cancellable=True)

    def _show_lines(self, no, res):
        if res["lines"]:
            txt = "経由路線(推測): " + " → ".join(
                f"{l['name']}({l['stops'][0]}〜{l['stops'][-1]} {len(l['stops'])}駅)" for l in res["lines"])
        else:
            txt = "経由路線: 推測できませんでした"
        if res["uncovered"]:
            txt += f"   路線が分からない駅: {'・'.join(res['uncovered'][:6])}{'…' if len(res['uncovered']) > 6 else ''}"
        self._lines_text[no] = txt
        if no == self.cur_train:
            self.lbl_lines.config(text=txt)
        self._update_status("経由路線を推測しました。")

    def open_line_dialog(self):
        win = tk.Toplevel(self)
        win.title("路線から駅を選ぶ")
        win.geometry("840x520")
        win.transient(self)
        name2kid = {}
        for r in self.boards.stations():
            name2kid.setdefault(r["name"], r["kid"])
        top = ttk.Frame(win)
        top.pack(fill="x", padx=8, pady=6)
        ttk.Label(top, text="基準の駅").pack(side="left")
        cur = self.var_vst.get()
        var = tk.StringVar(value=cur if cur in name2kid else ("深圳" if "深圳" in name2kid else ""))
        cbx = ttk.Combobox(top, textvariable=var, values=list(name2kid), width=14)
        cbx.pack(side="left", padx=4)
        top2 = ttk.Frame(win)
        top2.pack(fill="x", padx=8, pady=(0, 4))
        ttk.Label(top2, text="URLまたはID").pack(side="left")
        urlvar = tk.StringVar()
        ttk.Entry(top2, textvariable=urlvar, width=56).pack(side="left", padx=4)
        ttk.Button(top2, text="開く", command=lambda: open_url()).pack(side="left")
        ttk.Label(top2, text="路線 …/rail/ID ・ 駅 …/geo/ID(IDだけでも可)").pack(side="left", padx=6)
        lbl = ttk.Label(win, text="駅を選んで「路線を調べる」を押すか、路線・駅のURLを貼り付けてください。")
        lbl.pack(fill="x", padx=8)
        body = ttk.Frame(win)
        body.pack(fill="both", expand=True, padx=8, pady=6)
        left = ttk.Frame(body)
        left.pack(side="left", fill="both", expand=True)
        ttk.Label(left, text="路線(前の駅 / 次の駅)").pack(anchor="w")
        lb1 = tk.Listbox(left, exportselection=False, width=46)
        lb1.pack(fill="both", expand=True)
        right = ttk.Frame(body)
        right.pack(side="left", fill="both", expand=True, padx=(8, 0))
        ttk.Label(right, text="路線の駅(●取得済み ○未取得 −IDなし)").pack(anchor="w")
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
                prev = "・".join(x["adj"] for x in l["prev"] if x["adj"]) or "—"
                nxt = "・".join(x["adj"] for x in l["next"] if x["adj"]) or "—"
                lb1.insert("end", f"{l['name']}    {prev} / {nxt}")
            lbl.config(text=f"{var.get()}: {len(res['lines'])}路線。路線を選ぶと、その駅一覧が出ます。" if res["lines"]
                       else "路線が見つかりません。")

        def find_lines():
            kid = name2kid.get(var.get().strip())
            if not kid:
                lbl.config(text="駅が見つかりません。先に「駅名で検索して追加」で追加してください。")
                return
            self._update_status("路線を調べています…")
            self._run(lambda: core.get_station_lines(kid, self.store), show_lines)

        def show_stations(r, eid=""):
            if not win.winfo_exists():
                return
            st["stations"], st["eid"], st["rail"] = r["stations"], eid, (r.get("name") or eid[:8])
            self.cb_vline["values"] = ["(すべて)"] + self._line_names()
            for x in r["stations"]:
                if x["kid"]:
                    self.boards.known.setdefault(x["kid"], x["name"])
            fill_stations()
            lbl.config(text=f"{r.get('name', '')}: {len(r['stations'])}駅。取得する駅を選んでください(複数可)。")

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
                lbl.config(text="URL(…/rail/… か …/geo/…)、または32桁のIDを貼り付けてください。")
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
                    raise core.NotFound("該当する路線・駅のデータが見つかりません(URLやIDを確認してください)")

            self._update_status("開いています…")
            self._run(work, opened)

        def filter_board():
            if not st["eid"]:
                lbl.config(text="先に路線を開いてください(路線を選ぶか、路線のURLを貼り付けます)。")
                return
            self.var_vline.set(st["rail"])
            self._refresh_view_stations()
            self.nb.select(4)

        def fetch_sel():
            picked = [st["stations"][i] for i in lb2.curselection() if st["stations"][i]["kid"]]
            if not picked:
                lbl.config(text="駅を選んでください(駅IDのない駅は取得できません)。")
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
                    self.nb.select(4)
                    return
            lbl.config(text="取得済み(●)の駅を選んでください。")

        ttk.Button(top, text="路線を調べる", command=find_lines).pack(side="left", padx=4)
        bar = ttk.Frame(win)
        bar.pack(fill="x", padx=8, pady=(0, 8))
        ttk.Button(bar, text="選んだ駅の発着表を取得", command=fetch_sel).pack(side="left")
        ttk.Button(bar, text="この駅を発車表に表示", command=show_board).pack(side="left", padx=6)
        ttk.Button(bar, text="この路線で発車表を絞り込む", command=filter_board).pack(side="left")
        ttk.Button(bar, text="閉じる", command=win.destroy).pack(side="right")
        lb1.bind("<<ListboxSelect>>", pick_line)
        self._board_listeners.append(fill_stations)

    def open_settings(self):
        net = core.NET
        s = net.settings
        win = tk.Toplevel(self)
        win.title("取得間隔と保存データ")
        win.transient(self)
        body = ttk.Frame(win, padding=12)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="URLから取得した情報は、すべて保存します。取得から下の時間以上たったものだけ、URLから取り直します\n"
                             "(それまでは保存データを使い、通信しません)。0 = いつも取り直す。", justify="left").grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, 8))
        vs = {}
        for i, (cat, label) in enumerate(core.CATEGORY_LABELS.items(), 1):
            ttk.Label(body, text=label).grid(row=i, column=0, sticky="w", pady=2)
            vs[cat] = tk.StringVar(value=f"{s.hours(cat):g}")
            ttk.Spinbox(body, from_=0, to=24 * 365, increment=1, textvariable=vs[cat], width=8).grid(row=i, column=1, padx=8)
            ttk.Label(body, text="時間").grid(row=i, column=2, sticky="w")
        r = len(core.CATEGORY_LABELS) + 1
        v_int = tk.StringVar(value=f"{s.d['interval']:g}")
        ttk.Label(body, text="通信と通信の間の最小間隔").grid(row=r, column=0, sticky="w", pady=(10, 2))
        ttk.Spinbox(body, from_=0, to=60, increment=0.1, textvariable=v_int, width=8).grid(row=r, column=1, padx=8, pady=(10, 2))
        ttk.Label(body, text="秒").grid(row=r, column=2, sticky="w", pady=(10, 2))
        v_off, v_alw = tk.BooleanVar(value=s.d["offline"]), tk.BooleanVar(value=s.d["always_network"])
        ttk.Checkbutton(body, text="保存データだけを使う(通信しない)", variable=v_off).grid(row=r + 2, column=0, columnspan=3, sticky="w")
        ttk.Checkbutton(body, text="保存データがあっても、いつも通信する", variable=v_alw).grid(row=r + 3, column=0, columnspan=3, sticky="w")
        v_xl = tk.StringVar(value=f"{s.d.get('excel_days', 31)}")
        ttk.Label(body, text="Excelの車両運用に出す日数(0 = 記録のあるすべての日)").grid(row=r + 1, column=0, sticky="w", pady=(10, 2))
        ttk.Spinbox(body, from_=0, to=3650, increment=10, textvariable=v_xl, width=8).grid(row=r + 1, column=1, padx=8, pady=(10, 2))
        ttk.Label(body, text="日").grid(row=r + 1, column=2, sticky="w", pady=(10, 2))
        if net.cache:
            st = net.cache.stats()
            info = (f"保存先: {net.cache.path}\n保存したURL {st['urls']}件(うち見つからなかったURL {st['not_found']}件)・"
                    f"車両の記録 {st['emu_records']}件({st['emus']}両)・列車の記録 {st['train_records']}件・{st['size_mb']}MB")
        else:
            info = "保存しない設定で動いています。"
        ttk.Label(body, text=info, foreground="#555555", justify="left").grid(row=r + 4, column=0, columnspan=3, sticky="w", pady=8)

        def save():
            try:
                hours = {c: float(v.get()) for c, v in vs.items()}
                interval = float(v_int.get())
                xl_days = int(float(v_xl.get()))
                if min(hours.values()) < 0 or interval < 0 or xl_days < 0:
                    raise ValueError
            except ValueError:
                messagebox.showerror("設定", "時間と間隔には、0以上の数を入れてください。", parent=win)
                return
            s.d["max_age_hours"].update(hours)
            s.d["interval"], s.d["offline"], s.d["always_network"] = interval, v_off.get(), v_alw.get()
            s.d["excel_days"] = xl_days
            s.save()
            self._update_status("取得間隔の設定を保存しました。")
            win.destroy()

        def reset():
            for c, v in vs.items():
                v.set(f"{core.DEFAULT_SETTINGS['max_age_hours'][c]:g}")
            v_int.set(f"{core.DEFAULT_SETTINGS['interval']:g}")
            v_off.set(False)
            v_alw.set(False)
            v_xl.set(f"{core.DEFAULT_SETTINGS['excel_days']}")

        bar = ttk.Frame(body)
        bar.grid(row=r + 5, column=0, columnspan=3, sticky="e")
        ttk.Button(bar, text="初期値に戻す", command=reset).pack(side="left", padx=4)
        ttk.Button(bar, text="保存", command=save).pack(side="left", padx=4)
        ttk.Button(bar, text="閉じる", command=win.destroy).pack(side="left")

    def on_batch(self):
        trains = list(dict.fromkeys(r["train"] for r in self.view_rows))
        if not trains:
            messagebox.showinfo("一括照合", "照合する列車がありません。発車表で駅を選び、必要なら種別などで絞り込んでください。")
            return
        skip = self.var_skip.get()
        todo = [t for t in trains if not (skip and self.store.is_checked(t))]
        mins = max(1, round(len(todo) * 0.7 / 60))
        if not messagebox.askyesno("一括照合", f"表示中の{len(trains)}本のうち、{len(todo)}本を照合します(目安 {mins}分)。\n"
                                              "運用は自動で保存され、記録のなかった列車も覚えます。\n\n続けますか?"):
            return
        try:
            days = max(1, min(30, int(self.var_days.get())))
        except (tk.TclError, ValueError):
            days = 10
        self.cancel.clear()
        self._update_status("一括照合を開始…")
        self._run(lambda: core.batch_check(self.api, trains, self.store, self.boards, days, skip,
                                           progress=lambda s: self.q.put(("msg", s, None)), cancel=self.cancel.is_set),
                  self._batch_done, on_error=self._batch_failed, cancellable=True)

    def on_cancel(self):
        self.cancel.set()
        self._update_status("中止しています…(いまの列車の処理が終わるまでお待ちください)")

    def _batch_done(self, st):
        self._refresh_saved()
        msg = (f"保存 {st['saved']}件 / 飛ばし {st['skipped']} / 車両記録なし {st['novehicle']} / "
               f"列車記録なし {st['notrain']} / 通信エラー {st['error']}" + ("  (中止しました)" if st["stopped"] else ""))
        self._update_status(f"一括照合: {msg}   ({core.NET.text()})")
        messagebox.showinfo("一括照合", f"{msg}\n\n{core.NET.text()}")

    def _batch_failed(self, exc):
        self._refresh_saved()
        self._update_status("一括照合を中断しました")
        messagebox.showerror("一括照合", f"通信エラーが続いたため中断しました。ここまでの結果は保存されています。\n\n{exc}")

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
        self._update_status(f"{no} の充当履歴を取得中…")
        self._run(lambda: self.api.train(no), self._show_train_history)

    def _show_train_history(self, rows):
        self.tv8.delete(*self.tv8.get_children())
        for r in reversed(rows[-15:]):
            self.tv8.insert("", "end", values=(r["date"].strftime("%m-%d %H:%M"), r["emu"]))
        self._update_status(f"{self.cur_train} の充当履歴を表示しました(直近{min(15, len(rows))}日)。")

    # ------------------------------------------------------------ 駅の設定
    def _refresh_boards(self):
        sel = self.tv5.selection()
        self.tv5.delete(*self.tv5.get_children())
        for r in self.boards.stations():
            self.tv5.insert("", "end", iid=r["kid"], values=(
                ("✓" if r["enabled"] else "") if r["loaded"] else "", r["name"],
                "取得済み" if r["loaded"] else "未取得", r["count"] or "", r["update"], r["kid"]),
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

    def _fetch_boards(self, kids, force=False):
        def work():
            ok, ng = [], []
            for i, kid in enumerate(kids, 1):
                self.q.put(("msg", f"発車表を取得中… {i}/{len(kids)}  {self.boards.known.get(kid, kid[:8])}", None))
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
            self._update_status(f"発車表を{len(ok)}駅取得しました。次の検索・表示から駅名と発時刻に反映されます。")
            if ng:
                messagebox.showwarning("発車表", "取得できなかった駅:\n" + "\n".join(ng))

        self._run(work, done)

    def on_board_fetch(self):
        kids = list(self.tv5.selection())
        if not kids:
            messagebox.showinfo("発車表", "取得する駅を一覧から選んでください(複数選択できます)。")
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
        kw = simpledialog.askstring("駅名で検索", "駅名(例: 常平)を入力してください。", parent=self)
        if not kw or not kw.strip():
            return
        self._update_status(f"「{kw.strip()}」を検索中…")
        self._run(lambda: core.search_stations(kw), lambda res: self._search_done(kw.strip(), res))

    def _search_done(self, kw, res):
        if not res:
            self._update_status("見つかりませんでした")
            messagebox.showinfo("駅名で検索", f"「{kw}」に当てはまる駅が見つかりません。")
            return
        win = tk.Toplevel(self)
        win.title(f"検索結果: {kw}")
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

        ttk.Button(win, text="追加して取得", command=add).pack(pady=(0, 8))
        self._update_status(f"{len(res)}件見つかりました。追加する駅を選んでください。")

    def on_board_add(self):
        text = simpledialog.askstring("発車表を追加", "駅ID(32桁の英数字)、または発車表のURLを貼り付けてください。",
                                      parent=self)
        if not text:
            return
        kid = core.BoardSet.parse_kid(text)
        if not kid:
            messagebox.showerror("発車表", "32桁の駅IDが見つかりません。")
            return
        self.boards.known.setdefault(kid, kid[:8])
        self._fetch_boards([kid])

    def on_board_remove(self):
        kids = [k for k in self.tv5.selection() if k in self.boards.boards]
        if kids and messagebox.askyesno("発車表", f"{len(kids)}駅の取得済み発車表を削除しますか?(駅の一覧には残ります)"):
            for k in kids:
                self.boards.remove(k)
            self._refresh_boards()

    # ------------------------------------------------------------ Excel
    def on_export(self):
        if not self.store.d["diagrams"]:
            messagebox.showinfo("Excel出力", "保存済みの運用がありません。先に検索して保存してください。")
            return
        path = filedialog.asksaveasfilename(title="Excelに出力", defaultextension=".xlsx",
                                            initialfile="china_emu_diagrams.xlsx",
                                            filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        try:
            core.export_excel(self.store, path, self.boards, cache=core.NET.cache)      # 日数は設定(0 = すべて)
        except ImportError:
            messagebox.showerror("Excel出力", "openpyxl が必要です。\n\n  pip install openpyxl\n\nを実行してください。")
            return
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("Excel出力", str(e))
            return
        self._update_status(f"出力しました: {path}")


if __name__ == "__main__":
    App().mainloop()
