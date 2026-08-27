"""
個人用・株式銘柄分析ダッシュボード
==================================
スマートフォンでの利用を想定した、個別銘柄のTradingViewチャート表示と
各種分析サイトへのワンタップアクセスをまとめたStreamlitアプリ（単一ファイル）。

起動方法:
    pip install -r requirements.txt
    streamlit run app.py

初回起動時、同じフォルダに stocks.csv が無ければ JPX（日本取引所グループ）の
東証上場銘柄一覧を自動取得し、pykakasi でふりがなを付与してから stocks.csv に
保存します（2回目以降はそのCSVを読み込むだけなので高速に起動します）。

※ JPX/Yahoo!ファイナンス等のURLは変更される可能性があります。自動取得に
  失敗した場合は、画面の案内に従って手動アップロードでも復旧できます。
"""

import html
import os
from datetime import datetime
from io import BytesIO

import pandas as pd
import pykakasi
import requests
import streamlit as st
import streamlit.components.v1 as components

# ------------------------------------------------------------------
# ページ設定（Streamlitコマンドの中で最初に呼び出す必要がある）
# ------------------------------------------------------------------
st.set_page_config(
    page_title="銘柄分析ダッシュボード",
    page_icon="📊",
    layout="centered",
    initial_sidebar_state="collapsed",
)

# ------------------------------------------------------------------
# 定数
# ------------------------------------------------------------------
STOCKS_CSV = "stocks.csv"
JPX_EXCEL_URL = "https://www.jpx.co.jp/markets/statistics-equities/misc/tvdivq0000001vg2-att/data_j.xls"
JPX_PAGE_URL = "https://www.jpx.co.jp/markets/statistics-equities/misc/01.html"
REQUEST_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/120.0 Safari/537.36"
    )
}
MAX_HISTORY = 5
CHART_HEIGHT = 480

# 市場区分ごとのバッジカラー（実データに基づく。無い区分は既定色にフォールバック）
MARKET_DOT = {
    "プライム（内国株式）": "#c9a227",
    "スタンダード（内国株式）": "#5c7cfa",
    "グロース（内国株式）": "#2e9e7a",
}
DEFAULT_DOT = "#5b6472"

# 分析・情報収集リンク（{code} は選択中の銘柄コードに置換される）
LINK_GROUPS = [
    {
        "label": "分析・予想",
        "accent": "red",
        "links": [
            ("📊", "みんかぶ 株価診断", "https://minkabu.jp/stock/{code}"),
            ("🔮", "みんかぶ 予想", "https://minkabu.jp/stock/{code}/analyst"),
        ],
    },
    {
        "label": "業績・株価情報",
        "accent": "teal",
        "links": [
            ("📈", "IR BANK 業績・配当", "https://irbank.net/{code}"),
            ("💹", "Yahoo!ファイナンス", "https://finance.yahoo.co.jp/quote/{code}.T"),
        ],
    },
    {
        "label": "株主優待",
        "accent": "rose",
        "links": [
            ("🎁", "株主優待情報", "https://finance.yahoo.co.jp/quote/{code}.T/incentive"),
        ],
    },
    {
        "label": "その他",
        "accent": "blue",
        "note": "※適時開示(TDnet)は銘柄コード直接指定に対応していないため、検索画面が開きます",
        "links": [
            ("🔍", "株探", "https://kabutan.jp/stock/?code={code}"),
            ("📢", "適時開示 (TDnet)", "https://www.release.tdnet.info/inbs/I_main_00.html"),
        ],
    },
]

# ------------------------------------------------------------------
# カスタムCSS（ダークモード・モバイル最適化）
# ------------------------------------------------------------------
st.markdown(
    """
<style>
@import url('https://fonts.googleapis.com/css2?family=Shippori+Mincho:wght@500;700;800&family=Zen+Kaku+Gothic+New:wght@400;500;700;900&display=swap');

:root {
    --bg-elevated: #121826;
    --bg-card: #141b29;
    --border: #232c3d;
    --text: #edeff3;
    --text-muted: #8b93a6;
    --gold: #c9a227;
    --red: #d8514f;
    --teal: #2e9e7a;
    --blue: #5c7cfa;
    --rose: #d96ba0;
}

html, body, [class*="css"] {
    font-family: 'Zen Kaku Gothic New', sans-serif;
}

.stApp {
    background: linear-gradient(180deg, #0a0e14 0%, #0d131f 100%);
    color: var(--text);
}

#MainMenu, footer, header { visibility: hidden; }

.block-container {
    padding-top: 1.6rem;
    padding-bottom: 3rem;
    padding-left: 1.1rem;
    padding-right: 1.1rem;
    max-width: 720px;
}

/* ---------- header ---------- */
.app-header .mark {
    font-family: 'Shippori Mincho', serif;
    font-weight: 800;
    font-size: 21px;
    color: var(--text);
    letter-spacing: 1px;
}
hr.app-rule {
    border: none;
    border-top: 1px solid var(--border);
    margin: 10px 0 18px 0;
}

/* ---------- form widgets ---------- */
.stSelectbox label, .stTextInput label {
    font-size: 13px !important;
    color: var(--text-muted) !important;
    font-weight: 600 !important;
}
div[data-baseweb="select"] > div {
    background-color: var(--bg-elevated) !important;
    border-color: var(--border) !important;
    border-radius: 14px !important;
}

/* ---------- buttons (history chips / actions) ---------- */
.stButton > button {
    border-radius: 999px;
    border: 1px solid var(--border);
    background-color: var(--bg-elevated);
    color: var(--text);
    padding: 4px 14px;
    font-size: 12.5px;
    font-weight: 600;
    min-height: 34px;
}
.stButton > button:hover {
    border-color: var(--gold);
    color: var(--gold);
}

.history-label {
    font-size: 12px;
    color: var(--text-muted);
    margin: 16px 0 6px 2px;
    letter-spacing: 1px;
}

/* ---------- stock card ---------- */
.stock-card {
    position: relative;
    background: linear-gradient(160deg, var(--bg-card) 0%, var(--bg-elevated) 100%);
    border: 1px solid var(--border);
    border-radius: 22px;
    padding: 28px 22px 22px 22px;
    margin: 18px 0 20px 0;
    text-align: center;
    box-shadow: 0 10px 30px rgba(0, 0, 0, 0.35);
    overflow: hidden;
}
.stock-card::before {
    content: "";
    position: absolute;
    top: 0; left: 0; right: 0;
    height: 3px;
    background: linear-gradient(90deg, var(--gold), var(--rose), var(--blue));
}
.stock-code-badge {
    display: inline-block;
    font-size: 13px;
    font-weight: 700;
    letter-spacing: 3px;
    color: var(--gold);
    border: 1px solid rgba(201, 162, 39, 0.4);
    border-radius: 999px;
    padding: 3px 14px;
    margin-bottom: 12px;
}
.stock-name {
    font-family: 'Shippori Mincho', serif;
    font-size: 27px;
    font-weight: 800;
    color: var(--text);
    line-height: 1.35;
    margin: 4px 0 6px 0;
    overflow-wrap: break-word;
}
.stock-furigana {
    font-size: 13px;
    color: var(--text-muted);
    letter-spacing: 0.5px;
}
.stock-market {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    margin-top: 14px;
    font-size: 11.5px;
    color: var(--text-muted);
    letter-spacing: 0.5px;
}
.stock-market .dot {
    width: 7px; height: 7px;
    border-radius: 50%;
    display: inline-block;
}

/* ---------- link tiles ---------- */
.link-section-label {
    font-size: 12.5px;
    font-weight: 700;
    color: var(--text-muted);
    letter-spacing: 1.5px;
    margin: 20px 2px 8px 2px;
}
.link-note {
    font-size: 11px;
    color: var(--text-muted);
    margin: 6px 2px 0 2px;
}
.link-grid {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 10px;
}
.link-grid.single { grid-template-columns: 1fr; }
.link-tile {
    display: flex;
    align-items: center;
    gap: 10px;
    text-decoration: none !important;
    border-radius: 16px;
    padding: 14px 16px;
    min-height: 30px;
    border: 1px solid var(--border);
    transition: transform 0.12s ease;
}
.link-tile:active { transform: scale(0.97); }
.link-tile .icon { font-size: 18px; }
.link-tile .name {
    font-size: 13.5px;
    font-weight: 700;
    color: var(--text) !important;
    line-height: 1.3;
}
.link-tile.accent-red   { border-color: rgba(216, 81, 79, 0.35); background: linear-gradient(135deg, rgba(216,81,79,0.16), rgba(216,81,79,0.04)); }
.link-tile.accent-teal  { border-color: rgba(46, 158, 122, 0.35); background: linear-gradient(135deg, rgba(46,158,122,0.16), rgba(46,158,122,0.04)); }
.link-tile.accent-rose  { border-color: rgba(217, 107, 160, 0.35); background: linear-gradient(135deg, rgba(217,107,160,0.16), rgba(217,107,160,0.04)); }
.link-tile.accent-blue  { border-color: rgba(92, 124, 250, 0.35); background: linear-gradient(135deg, rgba(92,124,250,0.16), rgba(92,124,250,0.04)); }

/* ---------- empty state ---------- */
.empty-state {
    text-align: center;
    padding: 46px 20px;
    color: var(--text-muted);
    border: 1px dashed var(--border);
    border-radius: 18px;
    margin-top: 10px;
    font-size: 14px;
}

@media (max-width: 380px) {
    .stock-name { font-size: 23px; }
}
</style>
""",
    unsafe_allow_html=True,
)


# ------------------------------------------------------------------
# データ層：JPXからの取得・整形・ふりがな付与・保存/読込
# ------------------------------------------------------------------
def _clean_code(x) -> str:
    """コード列の値を文字列に統一する（例: 7203.0 -> '7203'、130A -> '130A' はそのまま）"""
    s = str(x).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s


def normalize_master_columns(raw: pd.DataFrame) -> pd.DataFrame:
    """JPXファイル特有の表記ゆれを吸収しつつ、必要な列だけに整形する"""
    code_col = next(
        (c for c in raw.columns if "コード" in str(c) and "業種" not in str(c) and "規模" not in str(c)),
        None,
    )
    name_col = next((c for c in raw.columns if "銘柄名" in str(c)), None)
    market_col = next((c for c in raw.columns if "市場" in str(c) and "区分" in str(c)), None)

    if code_col is None or name_col is None:
        raise ValueError("列構成が想定と異なります（コード / 銘柄名 列が見つかりません）")

    rename_map = {code_col: "コード", name_col: "銘柄名"}
    keep = [code_col, name_col]
    if market_col:
        rename_map[market_col] = "市場区分"
        keep.append(market_col)

    df = raw[keep].rename(columns=rename_map).copy()
    df = df.dropna(subset=["コード", "銘柄名"])
    df["コード"] = df["コード"].apply(_clean_code)
    df["銘柄名"] = df["銘柄名"].astype(str).str.strip()
    if "市場区分" in df.columns:
        df["市場区分"] = df["市場区分"].astype(str).str.strip()
    else:
        df["市場区分"] = ""
    df = df.drop_duplicates(subset="コード").reset_index(drop=True)
    return df


@st.cache_data(show_spinner="📥 JPXから銘柄マスタを取得しています…（初回のみ）")
def fetch_jpx_master() -> pd.DataFrame:
    """JPX公式サイトから東証上場銘柄一覧（Excel）を取得して整形する"""
    resp = requests.get(JPX_EXCEL_URL, headers=REQUEST_HEADERS, timeout=30)
    resp.raise_for_status()
    raw = pd.read_excel(BytesIO(resp.content))
    return normalize_master_columns(raw)


@st.cache_data(show_spinner="🈁 ふりがなを生成しています…（初回のみ・数十秒かかる場合があります）")
def add_furigana(df: pd.DataFrame) -> pd.DataFrame:
    """pykakasiで銘柄名からひらがなの読みを自動生成する"""
    kks = pykakasi.kakasi()

    def to_hira(name: str) -> str:
        try:
            return "".join(item["hira"] for item in kks.convert(name))
        except Exception:
            return ""

    df = df.copy()
    df["ふりがな"] = df["銘柄名"].apply(to_hira)
    return df


@st.cache_data(show_spinner=False)
def read_master_csv(path: str) -> pd.DataFrame:
    return pd.read_csv(path, dtype={"コード": str})


def load_stock_master(force_refresh: bool = False):
    """stocks.csv があればそれを読み込み、無ければJPXから自動生成する。
    戻り値: (DataFrame or None, エラーメッセージ or None)
    """
    if force_refresh:
        fetch_jpx_master.clear()
        add_furigana.clear()
        read_master_csv.clear()
        if os.path.exists(STOCKS_CSV):
            os.remove(STOCKS_CSV)

    if os.path.exists(STOCKS_CSV):
        try:
            df = read_master_csv(STOCKS_CSV)
            if {"コード", "銘柄名", "ふりがな"}.issubset(df.columns):
                df["コード"] = df["コード"].astype(str)
                if "市場区分" not in df.columns:
                    df["市場区分"] = ""
                return df, None
        except Exception:
            pass  # 壊れていたら下の自動取得にフォールバック

    try:
        base = fetch_jpx_master()
        df = add_furigana(base)
        df.to_csv(STOCKS_CSV, index=False)
        read_master_csv.clear()
        return df, None
    except Exception as e:
        return None, str(e)


@st.cache_data(show_spinner=False)
def build_search_index(df: pd.DataFrame):
    """st.selectbox の検索窓でコード/銘柄名/ふりがなを横断検索できるよう、
    1つのラベル文字列に結合しておく。st.selectbox は入力文字列を選択肢の
    ラベルに対して部分一致でフィルタするため、追加ライブラリなしで
    インクリメンタルサーチが実現できる。"""
    codes = df["コード"].tolist()
    labels = (df["コード"] + "｜" + df["銘柄名"] + "｜" + df["ふりがな"]).tolist()
    label_map = dict(zip(codes, labels))
    name_map = dict(zip(codes, df["銘柄名"]))
    furigana_map = dict(zip(codes, df["ふりがな"]))
    market_series = df["市場区分"] if "市場区分" in df.columns else pd.Series([""] * len(df))
    market_map = dict(zip(codes, market_series))
    return codes, label_map, name_map, furigana_map, market_map


# ------------------------------------------------------------------
# セッション状態
# ------------------------------------------------------------------
def init_session_state():
    if "selected_code" not in st.session_state:
        st.session_state.selected_code = None
    if "history" not in st.session_state:
        st.session_state.history = []


def _push_history(code: str):
    hist = [c for c in st.session_state.history if c != code]
    hist.insert(0, code)
    st.session_state.history = hist[:MAX_HISTORY]


def select_stock(code: str):
    st.session_state.selected_code = code
    _push_history(code)


def _on_select_change():
    code = st.session_state.get("stock_selectbox")
    if code:
        select_stock(code)


def _on_chip_click(code: str):
    st.session_state["stock_selectbox"] = code
    select_stock(code)


# ------------------------------------------------------------------
# UI: ヘッダー
# ------------------------------------------------------------------
def render_header():
    st.markdown(
        '<div class="app-header"><span class="mark">株式ダッシュボード</span></div>'
        '<hr class="app-rule" />',
        unsafe_allow_html=True,
    )


# ------------------------------------------------------------------
# UI: 検索 & 履歴チップ
# ------------------------------------------------------------------
def render_search(codes, label_map):
    st.selectbox(
        "銘柄コード・銘柄名・ふりがなで検索",
        options=codes,
        format_func=lambda c: label_map.get(c, c),
        index=None,
        placeholder="例）7203 / トヨタ自動車 / とよたじどうしゃ",
        key="stock_selectbox",
        on_change=_on_select_change,
    )


def render_history_chips(name_map):
    if not st.session_state.history:
        return
    st.markdown('<div class="history-label">🕘 最近見た銘柄</div>', unsafe_allow_html=True)
    cols = st.columns(len(st.session_state.history))
    for col, code in zip(cols, st.session_state.history):
        name = name_map.get(code, "")
        short = (name[:5] + "…") if len(name) > 5 else name
        col.button(
            f"{code} {short}",
            key=f"chip_{code}",
            on_click=_on_chip_click,
            args=(code,),
            use_container_width=True,
        )


# ------------------------------------------------------------------
# UI: 銘柄基本情報カード
# ------------------------------------------------------------------
def render_stock_card(code, name_map, furigana_map, market_map):
    name = html.escape(name_map.get(code, "―"))
    furigana = html.escape(furigana_map.get(code, ""))
    market_raw = market_map.get(code, "") or "市場区分不明"
    market = html.escape(market_raw)
    dot_color = MARKET_DOT.get(market_raw, DEFAULT_DOT)
    code_esc = html.escape(code)

    st.markdown(
        f"""
        <div class="stock-card">
            <span class="stock-code-badge">{code_esc}</span>
            <div class="stock-name">{name}</div>
            <div class="stock-furigana">{furigana}</div>
            <div class="stock-market"><span class="dot" style="background:{dot_color};"></span>{market}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


# ------------------------------------------------------------------
# UI: TradingViewチャート埋め込み
# ------------------------------------------------------------------
def render_tradingview_widget(code: str):
    symbol = f"TSE:{code}"
    # components.html は独立したiframe文書としてレンダリングされるため、
    # 装飾用の<style>もこのHTML文字列の内側に含める必要がある
    # （st.markdownで注入した外側のCSSはiframe内には届かない）。
    widget_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
    <style>
      html, body {{ margin:0; padding:0; background:#141b29; }}
      .wrap {{
        border-radius:16px;
        overflow:hidden;
        border:1px solid #232c3d;
        height:{CHART_HEIGHT}px;
      }}
    </style>
    </head>
    <body>
      <div class="wrap">
        <div class="tradingview-widget-container">
          <div id="tv_{code}"></div>
          <script type="text/javascript" src="https://s3.tradingview.com/tv.js"></script>
          <script type="text/javascript">
          new TradingView.widget({{
            "width": "100%",
            "height": {CHART_HEIGHT},
            "symbol": "{symbol}",
            "interval": "D",
            "timezone": "Asia/Tokyo",
            "theme": "dark",
            "style": "1",
            "locale": "ja",
            "toolbar_bg": "#121826",
            "enable_publishing": false,
            "hide_side_toolbar": true,
            "allow_symbol_change": false,
            "studies": ["Volume@tv-basicstudies", "MACD@tv-basicstudies"],
            "container_id": "tv_{code}"
          }});
          </script>
        </div>
      </div>
    </body>
    </html>
    """
    components.html(widget_html, height=CHART_HEIGHT + 8)


# ------------------------------------------------------------------
# UI: 外部リンクタイル
# ------------------------------------------------------------------
def render_link_tiles(code: str):
    code_esc = html.escape(code)
    for group in LINK_GROUPS:
        st.markdown(f'<div class="link-section-label">{html.escape(group["label"])}</div>', unsafe_allow_html=True)
        grid_class = "link-grid single" if len(group["links"]) == 1 else "link-grid"
        tiles = ""
        for icon, name, url_template in group["links"]:
            url = url_template.format(code=code_esc)
            tiles += (
                f'<a class="link-tile accent-{group["accent"]}" href="{url}" '
                f'target="_blank" rel="noopener noreferrer">'
                f'<span class="icon">{icon}</span><span class="name">{html.escape(name)}</span></a>'
            )
        st.markdown(f'<div class="{grid_class}">{tiles}</div>', unsafe_allow_html=True)
        if group.get("note"):
            st.markdown(f'<div class="link-note">{html.escape(group["note"])}</div>', unsafe_allow_html=True)


# ------------------------------------------------------------------
# UI: 設定・銘柄マスタ管理
# ------------------------------------------------------------------
def render_settings_section(df: pd.DataFrame):
    with st.expander("⚙️ 設定・銘柄マスタの管理"):
        st.caption(f"銘柄マスタ: {len(df):,} 件を読み込み中")
        if os.path.exists(STOCKS_CSV):
            mtime = datetime.fromtimestamp(os.path.getmtime(STOCKS_CSV))
            st.caption(f"最終取得: {mtime.strftime('%Y-%m-%d %H:%M')}")
        if st.button("🔄 JPXから銘柄マスタを再取得する", use_container_width=True):
            st.session_state["_force_refresh"] = True
            st.rerun()


# ------------------------------------------------------------------
# UI: 自動取得に失敗した場合の手動アップロード救済フロー
# ------------------------------------------------------------------
def render_manual_upload_fallback(err: str):
    st.error("⚠️ 銘柄マスタの自動取得に失敗しました。JPX側のURL/ファイル形式が変更された可能性があります。")
    with st.expander("エラー詳細"):
        st.code(err or "unknown error")
    st.markdown(
        f"お手数ですが、[JPXの東証上場銘柄一覧ページ]({JPX_PAGE_URL}) から"
        "最新のExcel/CSVファイルをダウンロードし、下からアップロードしてください。"
    )
    uploaded = st.file_uploader("銘柄一覧ファイル（xls / xlsx / csv）", type=["xls", "xlsx", "csv"])
    if uploaded is not None:
        try:
            if uploaded.name.lower().endswith(".csv"):
                raw = pd.read_csv(uploaded)
            else:
                raw = pd.read_excel(uploaded)
            normalized = normalize_master_columns(raw)
            normalized = add_furigana(normalized)
            normalized.to_csv(STOCKS_CSV, index=False)
            read_master_csv.clear()
            st.success("✅ 読み込みました。再読み込みします…")
            st.rerun()
        except Exception as e:
            st.error(f"読み込みに失敗しました: {e}")


# ------------------------------------------------------------------
# メイン
# ------------------------------------------------------------------
def main():
    init_session_state()
    render_header()

    force_refresh = st.session_state.pop("_force_refresh", False)
    df, err = load_stock_master(force_refresh=force_refresh)

    if df is None or df.empty:
        render_manual_upload_fallback(err)
        st.stop()

    codes, label_map, name_map, furigana_map, market_map = build_search_index(df)

    # 銘柄マスタが更新され、履歴/選択中の銘柄が失効している場合の後始末
    valid_codes = set(codes)
    st.session_state.history = [c for c in st.session_state.history if c in valid_codes]
    if st.session_state.selected_code not in valid_codes:
        st.session_state.selected_code = None
    if st.session_state.get("stock_selectbox") not in valid_codes:
        st.session_state.pop("stock_selectbox", None)

    render_search(codes, label_map)
    render_history_chips(name_map)

    selected = st.session_state.selected_code
    if selected and selected in name_map:
        render_stock_card(selected, name_map, furigana_map, market_map)
        render_tradingview_widget(selected)
        render_link_tiles(selected)
    else:
        st.markdown(
            '<div class="empty-state">👆 上の検索窓から銘柄を選択してください</div>',
            unsafe_allow_html=True,
        )

    render_settings_section(df)


if __name__ == "__main__":
    main()