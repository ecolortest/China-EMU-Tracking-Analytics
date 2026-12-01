"""表示言語(i18n)。

- 言語は、起動時に1回だけ決まる(環境変数 EMU_LANG → settings.json の "lang" → 日本語)。切り替えは、設定を保存して、アプリを再起動したあとに反映する。
  (画面の部品や、モジュールの先頭で作る定数も、同じ言語になるようにするため)
- コードの中の日本語の文字列は、tl("日本語") で包む。日本語のときは、そのまま返す。他の言語のときは、lang_<言語>.py の CATALOG(日本語 -> 訳)で引く。
- 文字列に値を入れるときは、tl("{n}本", n=3) や tl("{0}と{1}", a, b)。訳の中でも、同じ名前・番号の {…} を使う。
- 言語を足すには: LANGS・DATA_LOCALE に足し、lang_<言語>.py を作る(tests/test_i18n.py が、訳の抜けと、{…} の食い違いを調べる)。
"""
import importlib
import json
import os

LANGS = {"ja": "日本語", "en": "English", "id": "Bahasa Indonesia"}     # 言語の一覧(その言語自身の名前で表示する)
# cnrail.geogv.org の locale(駅名・路線名などの言語)。サイトには jajp・enus・zhcn がある。インドネシア語(id)の locale があるかは未確認なので、
# いまは enus(英語の駅名)。対応していると分かったら、ここだけ変える(例: "id": "idid")。発車表と保存データは、locale ごとに別なので、他は変えなくてよい。
DATA_LOCALE = {"ja": "jajp", "en": "enus", "id": "enus"}
SETTINGS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "settings.json")


def _initial() -> str:
    env = os.environ.get("EMU_LANG", "").strip()
    if env in LANGS:
        return env
    try:
        with open(SETTINGS_FILE, encoding="utf-8") as f:
            lang = json.load(f).get("lang", "ja")
        return lang if lang in LANGS else "ja"
    except (OSError, ValueError, AttributeError):
        return "ja"


LANG = _initial()
_cats: dict = {}
MISSING: set = set()                                     # 訳がなくて、日本語のまま出した文字列(テスト用)


def catalog(lang: str) -> dict:
    if lang == "ja":
        return {}
    if lang not in _cats:
        try:
            _cats[lang] = importlib.import_module(f"lang_{lang}").CATALOG
        except ImportError:
            _cats[lang] = {}
    return _cats[lang]


def set_lang(lang: str) -> None:
    """言語を切り替える(テスト用。アプリでは、起動時に決めた言語のまま使う)。"""
    global LANG
    LANG = lang if lang in LANGS else "ja"


def tl(_s: str, /, *args, **kw) -> str:
    """文字列を、いまの言語にする。tl("{n}本", n=3) のように、値を入れられる。"""
    s = _s
    if LANG != "ja":
        s = catalog(LANG).get(_s)
        if s is None:
            MISSING.add(_s)
            s = _s
    return s.format(*args, **kw) if (args or kw) else s


def tlx(_ctx: str, _s: str, /, *args, **kw) -> str:
    """同じ日本語でも、意味が違うとき(曜日の「日」と、単位の「日」など)の翻訳。辞書の鍵は「文脈\x04日本語」。"""
    s = _s
    if LANG != "ja":
        s = catalog(LANG).get(_ctx + "\x04" + _s)
        if s is None:
            MISSING.add(_ctx + "\x04" + _s)
            s = _s
    return s.format(*args, **kw) if (args or kw) else s


def data_locale() -> str:
    """cnrail.geogv.org に渡す locale(jajp / enus)。"""
    return DATA_LOCALE.get(LANG, "jajp")


def all_translations(key: str) -> list:
    """ある文字列の、すべての言語での訳(日本語を含む)。保存してある表示名を、言語によらず読み取るために使う。"""
    out = [key]
    for lang in LANGS:
        v = catalog(lang).get(key)
        if v and v not in out:
            out.append(v)
    return out
