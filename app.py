from io import BytesIO
import json
import os
import urllib.parse
import pandas as pd
import plotly.graph_objects as go
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt
import streamlit as st
import streamlit.components.v1 as components
from fetch_and_save_0800 import (
    CACHE_FILE,
    PORTFOLIO_FILE,
    build_bundle,
    fetch_us_korean_name,
    is_korean_code,
    save_cache,
)

st.set_page_config(page_title="WRAP 포트폴리오 현황 | 미래에셋증권 일산WM", page_icon="🍊", layout="wide")

ORANGE_MAIN = "#F37321"
ORANGE_DARK = "#D95B08"
NAVY = "#0F172A"

st.markdown(
    f"""
    <style>
        .stApp, [data-testid="stAppViewContainer"] {{
            background: #FFF6EE !important;
            color: {NAVY} !important;
        }}
        /* 사이드바 다크 배경 위 글자 선명하게 보정 */
        [data-testid="stSidebar"] {{
            background-color: #1E293B !important;
        }}
        [data-testid="stSidebar"] h1,
        [data-testid="stSidebar"] h2,
        [data-testid="stSidebar"] h3,
        [data-testid="stSidebar"] h4,
        [data-testid="stSidebar"] label,
        [data-testid="stSidebar"] p,
        [data-testid="stSidebar"] span {{
            color: #F8FAFC !important;
        }}
        /* 메인 영역 버튼 글자 안 보이는 현상 해결 */
        .stButton > button, .stDownloadButton > button {{
            background-color: #0F172A !important;
            color: #FFFFFF !important;
            border: 1px solid #334155 !important;
            font-weight: 700 !important;
            border-radius: 8px !important;
        }}
        .stButton > button:hover, .stDownloadButton > button:hover {{
            background-color: {ORANGE_MAIN} !important;
            border-color: {ORANGE_MAIN} !important;
            color: #FFFFFF !important;
        }}

        .ppt-slide {{
            background: linear-gradient(135deg, {ORANGE_MAIN} 0%, {ORANGE_DARK} 100%);
            border-radius: 14px;
            padding: 18px 24px;
            margin: 22px 0 14px 0;
            box-shadow: 0 6px 18px rgba(217, 91, 8, 0.18);
        }}
        .ppt-header {{
            display: flex;
            justify-content: space-between;
            align-items: center;
            border-bottom: 1px solid rgba(255,255,255,0.35);
            padding-bottom: 8px;
        }}
        .ppt-brand {{
            font-size: 0.85rem;
            font-weight: 800;
            color: #FFFFFF !important;
            background: rgba(15, 23, 42, 0.35);
            padding: 4px 12px;
            border-radius: 6px;
        }}
        .ppt-title {{
            font-size: 1.35rem;
            font-weight: 800;
            margin: 0;
            color: #FFFFFF !important;
        }}
        .ppt-no {{
            font-size: 0.82rem;
            font-weight: 700;
            color: #FFFFFF !important;
        }}
        .ppt-slide-sub {{
            background: #FFFFFF;
            color: {NAVY} !important;
            border-radius: 8px;
            padding: 10px 16px;
            margin-top: 10px;
            font-size: 0.9rem;
            font-weight: 700;
        }}

        .wm-table-wrap {{
            width: 100%;
            overflow-x: auto;
            background: #FFFFFF;
            border-radius: 12px;
            border: 1.5px solid #FDBA74;
            margin-bottom: 16px;
            box-shadow: 0 3px 10px rgba(15, 23, 42, 0.05);
        }}
        table.wm-table {{
            width: 100%;
            min-width: 920px;
            table-layout: fixed;
            border-collapse: collapse;
            font-size: 0.9rem;
            color: {NAVY} !important;
        }}
        table.wm-table thead tr {{
            background: {NAVY} !important;
        }}
        table.wm-table th {{
            color: #FFFFFF !important;
            padding: 12px 10px;
            font-weight: 700;
            text-align: center;
            border-bottom: 3px solid {ORANGE_MAIN};
            white-space: nowrap;
        }}
        table.wm-table td {{
            color: {NAVY} !important;
            padding: 11px 10px;
            border-bottom: 1px solid #E2E8F0;
            text-align: center;
            vertical-align: middle;
            word-break: keep-all;
            line-height: 1.4;
        }}
        table.wm-table tbody tr:nth-child(even) {{
            background: #FFF9F5;
        }}
        .pos-ret {{ color: #DC2626 !important; font-weight: 800; }}
        .neg-ret {{ color: #2563EB !important; font-weight: 800; }}
        .sub-ret {{ display: block; font-size: 0.78rem; color: #475569 !important; font-weight: 600; margin-top: 2px; }}

        .kpi-grid {{
            display: grid;
            grid-template-columns: repeat(6, minmax(140px, 1fr));
            gap: 10px;
            margin: 12px 0 20px 0;
        }}
        .kpi-card {{
            background: #FFFFFF;
            border: 1.5px solid #FDBA74;
            border-top: 4px solid {ORANGE_MAIN};
            border-radius: 10px;
            padding: 12px 14px;
            text-align: center;
        }}
        .kpi-label {{
            font-size: 0.8rem;
            font-weight: 700;
            color: #475569 !important;
            margin-bottom: 6px;
        }}
        .kpi-val {{
            font-size: 1.12rem;
            font-weight: 800;
            color: {NAVY} !important;
        }}
        .kpi-sub {{
            font-size: 0.76rem;
            font-weight: 700;
            color: #64748B !important;
            margin-top: 3px;
        }}

        @media print {{
            @page {{ size: landscape; margin: 8mm; }}
            [data-testid="stSidebar"], .no-print, div[data-testid="stDataEditor"], button {{
                display: none !important;
            }}
            .ppt-slide, .wm-table-wrap, .kpi-grid {{
                break-inside: avoid;
            }}
        }}
    </style>
    """,
    unsafe_allow_html=True,
)


def render_wm_table(df: pd.DataFrame, col_widths: list[str] | None = None):
    if df is None or df.empty:
        return
    parts = ["<div class='wm-table-wrap'><table class='wm-table'>"]
    if col_widths and len(col_widths) == len(df.columns):
        parts.append("<colgroup>")
        for w in col_widths:
            parts.append(f"<col style='width:{w};'>")
        parts.append("</colgroup>")

    parts.append("<thead><tr>")
    for col in df.columns:
        parts.append(f"<th>{col}</th>")
    parts.append("</tr></thead><tbody>")

    for _, row in df.iterrows():
        parts.append("<tr>")
        for col in df.columns:
            val = str(row[col])
            cls = ""
            if "수익률" in col:
                if val.startswith("+") and not val.startswith("+0.00%"):
                    cls = "pos-ret"
                elif val.startswith("-"):
                    cls = "neg-ret"
            parts.append(f"<td class='{cls}'>{val}</td>")
        parts.append("</tr>")
    parts.append("</tbody></table></div>")
    st.markdown("".join(parts), unsafe_allow_html=True)


def normalize_holdings_df(raw_list: list[dict]) -> pd.DataFrame:
    """입력표 컬럼을 [종목코드, 매입가, 편입비중] 3개로 엄격히 고정 (과거 잘못된 종목명 잔재 완전 차단)"""
    cleaned = []
    for item in raw_list:
        code = str(item.get("종목코드") or "").strip().upper()
        if not code:
            continue
        cleaned.append(
            {
                "종목코드": code,
                "매입가": float(item.get("매입가") or 0.0),
                "편입비중": float(item.get("편입비중") or 0.0),
            }
        )
    return pd.DataFrame(cleaned, columns=["종목코드", "매입가", "편입비중"])


def load_portfolio_config():
    if os.path.exists(PORTFOLIO_FILE):
        try:
            with open(PORTFOLIO_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {
        "init_principal": 100_000_000.0,
        "current_total_balance": 116_500_000.0,
        "apply_fx_diff": False,
        "buy_fx": 1415.0,
        "cash_krw": 10_000_000.0,
        "cash_usd": 5_000.0,
        "holdings": [
            {"종목코드": "NVDA", "매입가": 120.0, "편입비중": 25.0},
            {"종목코드": "MU", "매입가": 98.0, "편입비중": 20.0},
            {"종목코드": "005930", "매입가": 68000.0, "편입비중": 20.0},
            {"종목코드": "000660", "매입가": 175000.0, "편입비중": 15.0},
            {"종목코드": "ANET", "매입가": 95.0, "편입비중": 0.0},
        ],
    }


def save_portfolio_config(cfg: dict):
    os.makedirs("data", exist_ok=True)
    with open(PORTFOLIO_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


def load_cache(codes: list[str]):
    """v3 스키마가 아닌 구버전 오염 캐시는 즉시 폐기하고 새로 조회"""
    if not os.path.exists(CACHE_FILE):
        return None
    try:
        with open(CACHE_FILE, "r", encoding="utf-8") as f:
            raw = json.load(f)
        if raw.get("schema_ver") != 3:
            return None
        for c in codes:
            item = raw.get("stocks", {}).get(c.strip().upper())
            if not item or "auto_name" not in item:
                return None

        def parse_df(j_str):
            if not j_str:
                return pd.DataFrame()
            d = json.loads(j_str)
            df = pd.DataFrame(d["data"], columns=d["columns"])
            if "Date" in df.columns:
                df["Date"] = pd.to_datetime(df["Date"])
                df.set_index("Date", inplace=True)
            return df

        stocks = {k: {**v, "hist": parse_df(v.get("hist"))} for k, v in raw["stocks"].items()}
        return {
            "schema_ver": 3,
            "updated_at": raw["updated_at"],
            "cur_fx": raw["cur_fx"],
            "fx_hist": parse_df(raw.get("fx_hist")),
            "sp_hist": parse_df(raw.get("sp_hist")),
            "stocks": stocks,
        }
    except Exception:
        return None


def strip_html(text: str) -> str:
    return str(text).replace("<span class='sub-ret'>", " ").replace("</span>", "").strip()


def build_pptx_bytes(summary_text: str, df1: pd.DataFrame, df2: pd.DataFrame, df3: pd.DataFrame) -> bytes:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    def add_orange_slide(title_txt: str, slide_num: str):
        slide = prs.slides.add_slide(blank)
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(0xF3, 0x73, 0x21)

        tb = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12.3), Inches(0.65))
        p = tb.text_frame.paragraphs[0]
        p.text = f"미래에셋증권 일산WM  |  {title_txt}  ({slide_num})"
        p.font.size = Pt(22)
        p.font.bold = True
        p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        return slide

    def add_df_table(slide, df: pd.DataFrame, top_in: float = 1.25, max_rows: int = 8):
        if df is None or df.empty:
            return
        sub = df.head(max_rows)
        rows_n, cols_n = len(sub) + 1, len(sub.columns)
        tbl = slide.shapes.add_table(rows_n, cols_n, Inches(0.5), Inches(top_in), Inches(12.3), Inches(4.5)).table
        for c_idx, col_name in enumerate(sub.columns):
            cell = tbl.cell(0, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(0x0F, 0x17, 0x2A)
            cell.text = str(col_name)
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(10)
                p.font.bold = True
                p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        for r_idx, (_, row) in enumerate(sub.iterrows(), start=1):
            for c_idx, val in enumerate(row):
                cell = tbl.cell(r_idx, c_idx)
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF) if r_idx % 2 == 1 else RGBColor(0xFF, 0xF4, 0xEA)
                cell.text = strip_html(val)
                for p in cell.text_frame.paragraphs:
                    p.font.size = Pt(9.5)
                    p.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)

    s1 = add_orange_slide("WRAP 포트폴리오 현황 요약", "1/2")
    box = s1.shapes.add_textbox(Inches(0.5), Inches(1.05), Inches(12.3), Inches(0.7))
    p = box.text_frame.paragraphs[0]
    p.text = summary_text
    p.font.size = Pt(12.5)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    add_df_table(s1, df1, top_in=1.85, max_rows=9)

    s2 = add_orange_slide("미국 주식 수급·옵션 시그널 & 국내 주식 투자자 수급", "2/2")
    add_df_table(s2, df2, top_in=1.15, max_rows=5)
    add_df_table(s2, df3, top_in=4.35, max_rows=5)

    out = BytesIO()
    prs.save(out)
    return out.getvalue()


cfg = load_portfolio_config()
if "holdings" not in st.session_state:
    st.session_state.holdings = normalize_holdings_df(cfg["holdings"])

with st.sidebar:
    st.markdown("### 🍊 미래에셋증권 일산WM 설정")
    init_principal = st.number_input("최초 편입 기준원금 (원)", min_value=1_000_000.0, value=float(cfg.get("init_principal", 100_000_000.0)), step=1_000_000.0)
    current_total_balance = st.number_input("현재 총잔고 (원)", min_value=0.0, value=float(cfg.get("current_total_balance", 116_500_000.0)), step=1_000_000.0)

    st.divider()
    st.markdown("#### 💱 환율 적용 방식")
    use_auto_fx = st.checkbox("현재 환율 실시간 자동 반영", value=True)
    manual_cur_fx = st.number_input("수동 현재 원/달러 환율", min_value=800.0, value=1415.0, step=5.0, disabled=use_auto_fx)
    apply_fx_diff = st.checkbox(
        "매입 당시 환율 별도 적용 (환차손익 반영)",
        value=bool(cfg.get("apply_fx_diff", False)),
    )
    buy_fx_input = st.number_input(
        "매입 당시 원/달러 환율",
        min_value=800.0,
        value=float(cfg.get("buy_fx", 1415.0)),
        step=5.0,
        disabled=not apply_fx_diff,
    )

    st.divider()
    st.markdown("#### 💵 보유 현금")
    cash_krw = st.number_input("원화 현금 (원)", min_value=0.0, value=float(cfg.get("cash_krw", 10_000_000.0)), step=500_000.0)
    cash_usd = st.number_input("달러 현금 ($)", min_value=0.0, value=float(cfg.get("cash_usd", 5_000.0)), step=500.0)

    st.divider()
    if st.button("🔄 지금 시세·수급 즉시 새로고침", use_container_width=True):
        codes_now = [str(x).strip().upper() for x in st.session_state.holdings["종목코드"].dropna().tolist() if str(x).strip()]
        fresh = build_bundle(codes_now)
        save_cache(fresh)
        st.session_state.market_bundle = fresh
        st.success("실시간 시세·종목명·수급 갱신 완료!")

# 입력 영역 (종목코드 / 매입가 / 편입비중 3가지만 깔끔하게 입력)
st.markdown(
    """
    <div class="ppt-slide no-print">
        <div class="ppt-header">
            <span class="ppt-brand">미래에셋증권 일산WM</span>
            <h1 class="ppt-title">WRAP 포트폴리오 입력 보드</h1>
            <span class="ppt-no">입력창 (PDF 인쇄 시 자동 숨김)</span>
        </div>
        <div class="ppt-slide-sub">
            [종목코드 · 매입가 · 편입비중] 3가지만 입력하면 한글 종목명과 실시간 현재가가 자동 매칭됩니다. (편입비중 0% = 관심종목)
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

edited_df = st.data_editor(
    st.session_state.holdings[["종목코드", "매입가", "편입비중"]],
    num_rows="dynamic",
    use_container_width=True,
    column_config={
        "종목코드": st.column_config.TextColumn("종목코드 (예: NVDA, MU, CRWV, 005930)", required=True),
        "매입가": st.column_config.NumberColumn("매입가 ($ 또는 원)", min_value=0.0, format="%.2f", required=True),
        "편입비중": st.column_config.NumberColumn("편입비중 (%)", min_value=0.0, max_value=100.0, format="%.2f", required=True),
    },
    key="holdings_editor_v3",
)
st.session_state.holdings = edited_df

codes_list = [str(x).strip().upper() for x in edited_df["종목코드"].dropna().tolist() if str(x).strip()]

# 구버전(v3 미만) 캐시가 세션에 남아있거나 신규 종목이 추가된 경우 즉시 재조회
if (
    "market_bundle" not in st.session_state
    or st.session_state.market_bundle.get("schema_ver") != 3
):
    cached = load_cache(codes_list)
    if cached is not None:
        st.session_state.market_bundle = cached
    else:
        with st.spinner("실시간 주가·한글 종목명·기관/옵션 수급을 정확하게 불러오는 중입니다..."):
            fresh = build_bundle(codes_list)
            save_cache(fresh)
            st.session_state.market_bundle = fresh

bundle = st.session_state.market_bundle
missing_codes = [c for c in codes_list if c not in bundle.get("stocks", {})]
if missing_codes:
    with st.spinner(f"신규 입력 종목({', '.join(missing_codes)}) 데이터를 조회 중입니다..."):
        fresh = build_bundle(codes_list)
        save_cache(fresh)
        st.session_state.market_bundle = fresh
        bundle = fresh

cur_fx = float(bundle["cur_fx"]) if use_auto_fx else float(manual_cur_fx)
effective_buy_fx = float(buy_fx_input) if apply_fx_diff else cur_fx
cash_usd_krw = cash_usd * cur_fx
total_cash_krw = cash_krw + cash_usd_krw

rows_table1 = []
rows_table2_us = []
rows_table3_kr = []
chart_items = []

total_buy_amount_krw = 0.0
total_eval_amount_krw = 0.0
active_stock_count = 0

for _, r in edited_df.iterrows():
    code = str(r.get("종목코드") or "").strip().upper()
    buy_price = float(r.get("매입가") or 0.0)
    buy_weight = float(r.get("편입비중") or 0.0)
    if not code or buy_price <= 0:
        continue

    info = bundle["stocks"].get(code, {})
    is_kr = info.get("is_kr", is_korean_code(code))
    # 항상 현재 종목코드에 1:1 매칭되는 정확한 한글 종목명만 사용
    name = info.get("auto_name") or (fetch_us_korean_name(code) if not is_kr else code)

    cur_price = float(info.get("cur_price") or 0.0)
    if cur_price <= 0:
        cur_price = buy_price

    is_watchlist = buy_weight <= 0.0
    invested_krw = init_principal * (buy_weight / 100.0)
    local_ret_pct = ((cur_price - buy_price) / buy_price) * 100.0

    if is_kr:
        qty = invested_krw / buy_price
        eval_krw = qty * cur_price
        final_ret_pct = local_ret_pct
        ret_display = f"{final_ret_pct:+.2f}%"
    else:
        invested_usd = invested_krw / effective_buy_fx
        qty = invested_usd / buy_price
        eval_krw = (qty * cur_price) * cur_fx
        final_ret_pct = (((cur_price * cur_fx) / (buy_price * effective_buy_fx)) - 1.0) * 100.0
        if apply_fx_diff and abs(final_ret_pct - local_ret_pct) > 0.01:
            ret_display = f"{final_ret_pct:+.2f}%<span class='sub-ret'>(달러주가 {local_ret_pct:+.2f}%)</span>"
        else:
            ret_display = f"{local_ret_pct:+.2f}%"

    cur_weight = (eval_krw / current_total_balance * 100.0) if (not is_watchlist and current_total_balance > 0) else 0.0

    if not is_watchlist:
        active_stock_count += 1
        total_buy_amount_krw += invested_krw
        total_eval_amount_krw += eval_krw

    rows_table1.append(
        {
            "구분": "관심종목" if is_watchlist else ("국내주식" if is_kr else "미국주식"),
            "종목명": f"{name} ({code})",
            "매입가": f"{buy_price:,.0f}원" if is_kr else f"${buy_price:,.2f}",
            "매입비중": "관심(0%)" if is_watchlist else f"{buy_weight:.2f}%",
            "현재가": f"{cur_price:,.0f}원" if is_kr else f"${cur_price:,.2f}",
            "현재평가액": "-" if is_watchlist else f"{eval_krw:,.0f}원",
            "현재비중": "-" if is_watchlist else f"{cur_weight:.2f}%",
            "수익률": ret_display,
        }
    )

    if not is_kr:
        rows_table2_us.append(
            {
                "종목명": f"{name} ({code})" + (" [관심]" if is_watchlist else ""),
                "수익률": ret_display,
                "헤지펀드·기관 수급동향": info.get("hf_trend", "-"),
                "옵션 수급동향 (PCR·Wall)": info.get("opt_trend", "-"),
                "매매시그널G": str(info.get("g_sig", "-")).replace("G-", ""),
                "매매시그널I": info.get("inv_sig", "-"),
            }
        )
    else:
        kr_flow = info.get("kr_flow", {})
        rows_table3_kr.append(
            {
                "종목명": f"{name} ({code})" + (" [관심]" if is_watchlist else ""),
                "수익률": ret_display,
                "외국인 수급 (최근5일)": kr_flow.get("foreign", "-"),
                "기관 수급 (최근5일)": kr_flow.get("institution", "-"),
                "사모펀드 수급 (최근5일)": kr_flow.get("private_fund", "-"),
            }
        )

    chart_items.append(
        {
            "code": code,
            "name": name,
            "is_kr": is_kr,
            "buy_price": buy_price,
            "cur_price": cur_price,
            "ret_pct": local_ret_pct,
            "hist": info.get("hist"),
        }
    )

sp_hist = bundle.get("sp_hist")
sp_ret_1y = 0.0
if sp_hist is not None and not sp_hist.empty and "Close" in sp_hist.columns:
    sp_close = sp_hist["Close"].dropna()
    if len(sp_close) >= 2:
        sp_ret_1y = (float(sp_close.iloc[-1]) / float(sp_close.iloc[0]) - 1.0) * 100.0

total_asset_eval = total_eval_amount_krw + total_cash_krw
uninvested_cash_init = max(init_principal - total_buy_amount_krw, 0.0)
portfolio_eval_on_init = total_eval_amount_krw + uninvested_cash_init
total_portfolio_ret_pct = ((portfolio_eval_on_init - init_principal) / init_principal * 100.0) if init_principal > 0 else 0.0

stock_weight_pct = (total_eval_amount_krw / current_total_balance * 100.0) if current_total_balance > 0 else 0.0
cash_weight_pct = (total_cash_krw / current_total_balance * 100.0) if current_total_balance > 0 else 0.0
vs_sp500_diff = total_portfolio_ret_pct - sp_ret_1y

summary_line = (
    f"총 종목수: {active_stock_count}개 | 매입총액: {total_buy_amount_krw:,.0f}원 | "
    f"주식비중: {stock_weight_pct:.1f}% (현금 {cash_weight_pct:.1f}%) | "
    f"총평가액: {total_asset_eval:,.0f}원 | 총 수익률: {total_portfolio_ret_pct:+.2f}% | "
    f"S&P500 대비: {vs_sp500_diff:+.2f}%p"
)

df1_out = pd.DataFrame(rows_table1)
df2_out = pd.DataFrame(rows_table2_us)
df3_out = pd.DataFrame(rows_table3_kr)

# 액션 바
act0, act1, act2, act3, act4 = st.columns([1.4, 1.8, 1, 1, 1])
with act0:
    if st.button("💾 08:00 자동갱신 목록 저장", use_container_width=True):
        save_portfolio_config(
            {
                "init_principal": init_principal,
                "current_total_balance": current_total_balance,
                "apply_fx_diff": apply_fx_diff,
                "buy_fx": buy_fx_input,
                "cash_krw": cash_krw,
                "cash_usd": cash_usd,
                "holdings": edited_df.dropna(subset=["종목코드"]).to_dict(orient="records"),
            }
        )
        st.success("저장 완료!")
with act1:
    client_email = st.text_input("고객 이메일 주소", placeholder="고객 이메일 입력 (예: client@example.com)", label_visibility="collapsed")
with act2:
    components.html(
        """
        <button onclick="window.parent.print()" style="
            width:100%; padding:8px 12px; border:none; border-radius:8px;
            background:#0F172A; color:#FFFFFF; font-weight:700; cursor:pointer;">
            PDF 변환 / 인쇄
        </button>
        """,
        height=42,
    )
with act3:
    subject = urllib.parse.quote("[미래에셋증권 일산WM] WRAP 포트폴리오 현황 안내")
    mail_body_txt = (
        "안녕하세요. 미래에셋증권 일산WM입니다.\n\n"
        f"[WRAP 포트폴리오 핵심 요약]\n{summary_line}\n\n"
        f"- 현재 원/달러 환율: {cur_fx:,.2f}원\n"
        f"- 보유 현금: 원화 {cash_krw:,.0f}원 / 달러 ${cash_usd:,.2f} ({cash_usd_krw:,.0f}원)\n"
        f"- 기준시각: {bundle['updated_at']}\n"
    )
    mailto_url = f"mailto:{client_email}?subject={subject}&body={urllib.parse.quote(mail_body_txt)}"
    st.markdown(
        f'<a class="no-print" href="{mailto_url}" style="display:block;text-align:center;padding:8px 12px;background:#F37321;color:#fff;font-weight:700;border-radius:8px;text-decoration:none;">메일 발송</a>',
        unsafe_allow_html=True,
    )
with act4:
    pptx_bytes = build_pptx_bytes(summary_line, df1_out, df2_out, df3_out)
    st.download_button(
        label="📊 PPTX 저장",
        data=pptx_bytes,
        file_name="WRAP_포트폴리오_현황_미래에셋증권_일산WM.pptx",
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        use_container_width=True,
    )

# REPORT 01: 표 1 및 하단 KPI 카드
st.markdown(
    f"""
    <div class="ppt-slide">
        <div class="ppt-header">
            <span class="ppt-brand">미래에셋증권 일산WM</span>
            <h2 class="ppt-title">WRAP 포트폴리오 현황 · 표 1 (보유종목 및 자산배분)</h2>
            <span class="ppt-no">REPORT 01 / 04</span>
        </div>
        <div class="ppt-slide-sub">
            현재환율: {cur_fx:,.2f}원/$ {"(매입환율 " + f"{effective_buy_fx:,.2f}원 적용)" if apply_fx_diff else "(순수 주가변동 기준)"}
            · 원화현금: {cash_krw:,.0f}원 · 달러현금: ${cash_usd:,.2f} ({cash_usd_krw:,.0f}원) · 업데이트: {bundle['updated_at']}
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

render_wm_table(df1_out, ["9%", "20%", "11%", "10%", "12%", "15%", "10%", "13%"])

ret_color = "#DC2626" if total_portfolio_ret_pct >= 0 else "#2563EB"
bm_color = "#DC2626" if vs_sp500_diff >= 0 else "#2563EB"

st.markdown(
    f"""
    <div class="kpi-grid">
        <div class="kpi-card">
            <div class="kpi-label">총 편입 종목수</div>
            <div class="kpi-val">{active_stock_count}개</div>
            <div class="kpi-sub">관심종목(0%) 제외</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-label">주식 매입총액</div>
            <div class="kpi-val">{total_buy_amount_krw:,.0f}원</div>
            <div class="kpi-sub">초기원금 대비 {total_buy_amount_krw / max(init_principal, 1) * 100:.1f}%</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-label">주식비중 / 현금비중</div>
            <div class="kpi-val">{stock_weight_pct:.1f}% / {cash_weight_pct:.1f}%</div>
            <div class="kpi-sub">현재 총잔고 대비</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-label">총 평가금액</div>
            <div class="kpi-val">{total_asset_eval:,.0f}원</div>
            <div class="kpi-sub">주식 + 원화·달러현금</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-label">총 수익률</div>
            <div class="kpi-val" style="color:{ret_color} !important;">{total_portfolio_ret_pct:+.2f}%</div>
            <div class="kpi-sub">편입 포트폴리오 기준</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-label">벤치마크(S&amp;P500) 대비</div>
            <div class="kpi-val" style="color:{bm_color} !important;">{vs_sp500_diff:+.2f}%p</div>
            <div class="kpi-sub">S&amp;P500 1년 {sp_ret_1y:+.2f}%</div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

# REPORT 02: 표 2(미국주식) & 표 3(국내주식)
st.markdown(
    """
    <div class="ppt-slide">
        <div class="ppt-header">
            <span class="ppt-brand">미래에셋증권 일산WM</span>
            <h2 class="ppt-title">표 2 · 미국 주식 기관·옵션 시그널 &amp; 표 3 · 국내 주식 수급동향</h2>
            <span class="ppt-no">REPORT 02 / 04</span>
        </div>
        <div class="ppt-slide-sub">
            미국 주식: 기관보유율·매집강도 + 옵션 PCR·Call/Put Wall 기반 시그널  |  국내 주식: 외국인·기관·사모펀드 최근 5거래일 누적 순매수
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

st.markdown("#### 🇺🇸 표 2 · 미국 주식 수급·옵션 동향 및 매매시그널")
if not df2_out.empty:
    render_wm_table(df2_out, ["16%", "10%", "25%", "25%", "14%", "10%"])
else:
    st.info("등록된 미국 주식이 없습니다.")

st.markdown("#### 🇰🇷 표 3 · 국내 주식 외국인 · 기관 · 사모펀드 수급동향")
if not df3_out.empty:
    render_wm_table(df3_out, ["22%", "12%", "22%", "22%", "22%"])
else:
    st.info("등록된 국내 주식이 없습니다.")

# REPORT 03: 종목별 개별 1년 주가 차트
st.markdown(
    """
    <div class="ppt-slide">
        <div class="ppt-header">
            <span class="ppt-brand">미래에셋증권 일산WM</span>
            <h2 class="ppt-title">종목별 1년 주가 추이 (개별 차트 · 매입가 기준선 표시)</h2>
            <span class="ppt-no">REPORT 03 / 04</span>
        </div>
        <div class="ppt-slide-sub">
            각 종목의 최근 1년 실제 주가 흐름과 내 매입가(남색 점선), 1년 최고·최저가를 개별 차트로 표시합니다.
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

if chart_items:
    cols = st.columns(2)
    for i, item in enumerate(chart_items):
        with cols[i % 2]:
            df_h = item["hist"]
            if df_h is not None and not df_h.empty and "Close" in df_h.columns:
                s = df_h["Close"].dropna()
                if len(s) > 1:
                    hi_1y = float(s.max())
                    lo_1y = float(s.min())
                    unit_fmt = ",.0f" if item["is_kr"] else ",.2f"
                    prefix = "" if item["is_kr"] else "$"
                    suffix = "원" if item["is_kr"] else ""

                    fig_ind = go.Figure()
                    fig_ind.add_trace(
                        go.Scatter(
                            x=s.index,
                            y=s.values,
                            mode="lines",
                            name="종가",
                            line=dict(color=ORANGE_MAIN, width=2.6),
                            fill="tozeroy",
                            fillcolor="rgba(243, 115, 33, 0.10)",
                        )
                    )
                    fig_ind.add_hline(
                        y=item["buy_price"],
                        line_dash="dash",
                        line_color=NAVY,
                        line_width=1.8,
                        annotation_text=f"매입가 {prefix}{format(item['buy_price'], unit_fmt)}{suffix}",
                        annotation_position="top left",
                        annotation_font=dict(color=NAVY, size=12, family="sans-serif"),
                    )
                    title_txt = (
                        f"<b>{item['name']} ({item['code']})</b>  |  "
                        f"현재 {prefix}{format(item['cur_price'], unit_fmt)}{suffix} ({item['ret_pct']:+.2f}%)<br>"
                        f"<span style='font-size:12px;color:#475569;'>1년 최고 {prefix}{format(hi_1y, unit_fmt)}{suffix} · 최저 {prefix}{format(lo_1y, unit_fmt)}{suffix}</span>"
                    )
                    fig_ind.update_layout(
                        title=dict(text=title_txt, font=dict(color=NAVY, size=15)),
                        height=320,
                        margin=dict(l=55, r=25, t=68, b=42),
                        paper_bgcolor="#FFFFFF",
                        plot_bgcolor="#FFFDFB",
                        font=dict(color=NAVY, size=12),
                        xaxis=dict(showgrid=True, gridcolor="#E2E8F0", tickfont=dict(color=NAVY, size=11), tickformat="%y.%m"),
                        yaxis=dict(showgrid=True, gridcolor="#E2E8F0", tickfont=dict(color=NAVY, size=11), tickprefix=prefix),
                        showlegend=False,
                    )
                    st.plotly_chart(fig_ind, use_container_width=True)

# REPORT 04: 내 랩 누적 수익률 vs S&P 500 비교 차트
st.markdown(
    """
    <div class="ppt-slide">
        <div class="ppt-header">
            <span class="ppt-brand">미래에셋증권 일산WM</span>
            <h2 class="ppt-title">WRAP 포트폴리오 누적 수익률 vs 벤치마크 (S&amp;P 500)</h2>
            <span class="ppt-no">REPORT 04 / 04</span>
        </div>
        <div class="ppt-slide-sub">
            편입비중 가중 기준 WRAP 포트폴리오 1년 누적 수익률(%)과 S&amp;P 500 수익률(%) 추이 비교
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

fig_bm = go.Figure()
if sp_hist is not None and not sp_hist.empty and "Close" in sp_hist.columns:
    sp_s = sp_hist["Close"].dropna()
    if len(sp_s) > 1:
        sp_cum = (sp_s / float(sp_s.iloc[0]) - 1.0) * 100.0
        fig_bm.add_trace(
            go.Scatter(
                x=sp_cum.index,
                y=sp_cum.values,
                mode="lines",
                name=f"S&P 500 ({sp_cum.iloc[-1]:+.2f}%)",
                line=dict(color="#475569", width=2.5, dash="dash"),
            )
        )

weighted_series = None
total_w = 0.0
for _, r in edited_df.iterrows():
    code = str(r.get("종목코드") or "").strip().upper()
    w = float(r.get("편입비중") or 0.0)
    if w <= 0 or code not in bundle.get("stocks", {}):
        continue
    df = bundle["stocks"][code].get("hist")
    if df is not None and not df.empty and "Close" in df.columns:
        s = df["Close"].dropna()
        if len(s) > 1:
            ret_curve = (s / float(s.iloc[0]) - 1.0) * 100.0
            part = ret_curve * w
            weighted_series = part if weighted_series is None else weighted_series.add(part, fill_value=0.0)
            total_w += w

if weighted_series is not None and total_w > 0:
    wrap_curve = weighted_series / total_w
    fig_bm.add_trace(
        go.Scatter(
            x=wrap_curve.index,
            y=wrap_curve.values,
            mode="lines",
            name=f"내 WRAP 포트폴리오 ({wrap_curve.iloc[-1]:+.2f}%)",
            line=dict(color=ORANGE_MAIN, width=3.2),
        )
    )

fig_bm.add_hline(y=0, line_color="#94A3B8", line_width=1)
fig_bm.update_layout(
    title=dict(text="<b>1년 누적 수익률 비교 (%)</b>", font=dict(color=NAVY, size=16)),
    height=380,
    hovermode="x unified",
    margin=dict(l=55, r=30, t=55, b=45),
    paper_bgcolor="#FFFFFF",
    plot_bgcolor="#FFFDFB",
    font=dict(color=NAVY, size=12),
    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, font=dict(color=NAVY, size=12)),
    xaxis=dict(showgrid=True, gridcolor="#E2E8F0", tickfont=dict(color=NAVY, size=11), tickformat="%y.%m"),
    yaxis=dict(showgrid=True, gridcolor="#E2E8F0", tickfont=dict(color=NAVY, size=11), ticksuffix="%"),
)
st.plotly_chart(fig_bm, use_container_width=True)
