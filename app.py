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
    is_korean_code,
    save_cache,
)

st.set_page_config(page_title="WRAP 포트폴리오 현황 | 미래에셋증권 일산WM", page_icon="🍊", layout="wide")

ORANGE_MAIN = "#FF6B00"
ORANGE_DARK = "#E05A00"
ORANGE_BG = "#FFF4EA"
ORANGE_CARD = "#FFF9F4"
NAVY = "#1E293B"

st.markdown(
    f"""
    <style>
        .stApp {{
            background: linear-gradient(160deg, {ORANGE_BG} 0%, #FFE8D4 55%, #FFD9B8 100%);
        }}
        .ppt-slide {{
            background: linear-gradient(135deg, {ORANGE_MAIN} 0%, {ORANGE_DARK} 100%);
            border: 2px solid #FF852E;
            border-radius: 16px;
            padding: 20px 26px;
            margin-bottom: 18px;
            box-shadow: 0 10px 24px rgba(224, 90, 0, 0.22);
            color: #FFFFFF;
        }}
        .ppt-slide-inner {{
            background: {ORANGE_CARD};
            color: {NAVY};
            border-radius: 12px;
            padding: 14px 18px;
            margin-top: 10px;
        }}
        .ppt-header {{
            display: flex;
            justify-content: space-between;
            align-items: center;
            border-bottom: 1px solid rgba(255,255,255,0.35);
            padding-bottom: 10px;
        }}
        .ppt-brand {{
            font-size: 0.85rem;
            font-weight: 800;
            letter-spacing: 0.5px;
            background: rgba(255,255,255,0.22);
            padding: 4px 10px;
            border-radius: 6px;
        }}
        .ppt-title {{
            font-size: 1.45rem;
            font-weight: 800;
            margin: 0;
            color: #FFFFFF;
        }}
        .ppt-no {{
            font-size: 0.85rem;
            font-weight: 700;
            opacity: 0.92;
        }}
        /* PPT 스타일 커스텀 테이블 */
        .wm-table-wrap {{
            background: #FFFFFF;
            border-radius: 12px;
            overflow: hidden;
            border: 1px solid #FED7AA;
            margin-bottom: 18px;
            box-shadow: 0 4px 12px rgba(30, 41, 59, 0.06);
        }}
        table.wm-table {{
            width: 100%;
            border-collapse: collapse;
            font-size: 0.92rem;
            color: {NAVY};
        }}
        table.wm-table thead tr {{
            background: {NAVY};
            color: #FFFFFF;
        }}
        table.wm-table th {{
            padding: 11px 12px;
            font-weight: 700;
            text-align: center;
            border-bottom: 2px solid {ORANGE_MAIN};
        }}
        table.wm-table td {{
            padding: 10px 12px;
            border-bottom: 1px solid #F1F5F9;
            text-align: center;
        }}
        table.wm-table tbody tr:nth-child(even) {{
            background: #FFF9F4;
        }}
        .pos-ret {{ color: #DC2626; font-weight: 700; }}
        .neg-ret {{ color: #2563EB; font-weight: 700; }}

        @media print {{
            @page {{ size: landscape; margin: 8mm; }}
            .stApp {{
                background: #FFF4EA !important;
                -webkit-print-color-adjust: exact !important;
                print-color-adjust: exact !important;
            }}
            [data-testid="stSidebar"],
            .no-print,
            div[data-testid="stDataEditor"],
            div[data-testid="stDownloadButton"],
            button {{
                display: none !important;
            }}
            .ppt-slide {{
                break-inside: avoid;
                box-shadow: none !important;
            }}
        }}
    </style>
    """,
    unsafe_allow_html=True,
)


def render_wm_table(df: pd.DataFrame):
    if df is None or df.empty:
        return
    html_rows = ["<div class='wm-table-wrap'><table class='wm-table'><thead><tr>"]
    for col in df.columns:
        html_rows.append(f"<th>{col}</th>")
    html_rows.append("</tr></thead><tbody>")
    for _, row in df.iterrows():
        html_rows.append("<tr>")
        for col in df.columns:
            val = str(row[col])
            cls = ""
            if "수익률" in col:
                if val.startswith("+") and val != "+0.00%":
                    cls = "pos-ret"
                elif val.startswith("-"):
                    cls = "neg-ret"
            html_rows.append(f"<td class='{cls}'>{val}</td>")
        html_rows.append("</tr>")
    html_rows.append("</tbody></table></div>")
    st.markdown("".join(html_rows), unsafe_allow_html=True)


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
        "buy_fx": 1380.0,
        "cash_krw": 10_000_000.0,
        "cash_usd": 5_000.0,
        "holdings": [
            {"종목코드": "NVDA", "종목명": "엔비디아", "매입가": 120.0, "편입비중": 25.0},
            {"종목코드": "AVGO", "종목명": "브로드컴", "매입가": 165.0, "편입비중": 20.0},
            {"종목코드": "005930", "종목명": "삼성전자", "매입가": 68000.0, "편입비중": 20.0},
            {"종목코드": "000660", "종목명": "SK하이닉스", "매입가": 175000.0, "편입비중": 15.0},
            {"종목코드": "ANET", "종목명": "아리스타네트웍스", "매입가": 95.0, "편입비중": 0.0},
        ],
    }


def save_portfolio_config(cfg: dict):
    os.makedirs("data", exist_ok=True)
    with open(PORTFOLIO_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


def load_cache(codes: list[str]):
    if not os.path.exists(CACHE_FILE):
        return None
    try:
        with open(CACHE_FILE, "r", encoding="utf-8") as f:
            raw = json.load(f)
        for c in codes:
            if c.strip().upper() not in raw.get("stocks", {}):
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
            "updated_at": raw["updated_at"],
            "cur_fx": raw["cur_fx"],
            "fx_hist": parse_df(raw.get("fx_hist")),
            "sp_hist": parse_df(raw.get("sp_hist")),
            "stocks": stocks,
        }
    except Exception:
        return None


def build_pptx_bytes(summary_text: str, df1: pd.DataFrame, df2: pd.DataFrame, df3: pd.DataFrame) -> bytes:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    def add_orange_slide(title_txt: str, slide_num: str):
        slide = prs.slides.add_slide(blank)
        bg = slide.background
        fill = bg.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(0xFF, 0x6B, 0x00)

        tb = slide.shapes.add_textbox(Inches(0.6), Inches(0.35), Inches(12.1), Inches(0.7))
        tf = tb.text_frame
        p = tf.paragraphs[0]
        p.text = f"미래에셋증권 일산WM  |  {title_txt}  ({slide_num})"
        p.font.size = Pt(24)
        p.font.bold = True
        p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        return slide

    def add_df_table(slide, df: pd.DataFrame, top_in: float = 1.3, max_rows: int = 10):
        if df is None or df.empty:
            return
        sub = df.head(max_rows)
        rows_n = len(sub) + 1
        cols_n = len(sub.columns)
        tbl_shape = slide.shapes.add_table(rows_n, cols_n, Inches(0.6), Inches(top_in), Inches(12.1), Inches(4.5))
        tbl = tbl_shape.table
        for c_idx, col_name in enumerate(sub.columns):
            cell = tbl.cell(0, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(0x1E, 0x29, 0x3B)
            cell.text = str(col_name)
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(11)
                p.font.bold = True
                p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        for r_idx, (_, row) in enumerate(sub.iterrows(), start=1):
            for c_idx, val in enumerate(row):
                cell = tbl.cell(r_idx, c_idx)
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(0xFF, 0xF9, 0xF4) if r_idx % 2 == 1 else RGBColor(0xFF, 0xEE, 0xDF)
                cell.text = str(val)
                for p in cell.text_frame.paragraphs:
                    p.font.size = Pt(10)
                    p.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)

    s1 = add_orange_slide("WRAP 포트폴리오 현황 요약", "1/3")
    box = s1.shapes.add_textbox(Inches(0.6), Inches(1.2), Inches(12.1), Inches(0.9))
    p = box.text_frame.paragraphs[0]
    p.text = summary_text
    p.font.size = Pt(13)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    add_df_table(s1, df1, top_in=2.15, max_rows=8)

    s2 = add_orange_slide("미국 주식 시그널(표 2) & 국내 주식 수급(표 3)", "2/3")
    add_df_table(s2, df2, top_in=1.25, max_rows=5)
    add_df_table(s2, df3, top_in=4.35, max_rows=5)

    s3 = add_orange_slide("포트폴리오 운용 브리핑", "3/3")
    cbox = s3.shapes.add_textbox(Inches(0.6), Inches(1.4), Inches(12.1), Inches(4.5))
    cp = cbox.text_frame.paragraphs[0]
    cp.text = "미래에셋증권 일산WM WRAP 포트폴리오 현황 안내\n\n" + summary_text
    cp.font.size = Pt(16)
    cp.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    out = BytesIO()
    prs.save(out)
    return out.getvalue()


cfg = load_portfolio_config()
if "holdings" not in st.session_state:
    st.session_state.holdings = pd.DataFrame(cfg["holdings"])

with st.sidebar:
    st.header("미래에셋증권 일산WM 설정")
    init_principal = st.number_input("최초 편입 기준원금 (원)", min_value=1_000_000.0, value=float(cfg["init_principal"]), step=1_000_000.0)
    current_total_balance = st.number_input("현재 총잔고 (원)", min_value=0.0, value=float(cfg["current_total_balance"]), step=1_000_000.0)
    buy_fx = st.number_input("매입 당시 원/달러 환율", min_value=500.0, value=float(cfg["buy_fx"]), step=5.0)
    use_auto_fx = st.checkbox("현재 환율 자동 반영", value=True)
    manual_cur_fx = st.number_input("수동 현재 원/달러 환율", min_value=500.0, value=1425.0, step=5.0, disabled=use_auto_fx)

    st.divider()
    st.subheader("보유 현금")
    cash_krw = st.number_input("원화 현금 (원)", min_value=0.0, value=float(cfg["cash_krw"]), step=500_000.0)
    cash_usd = st.number_input("달러 현금 ($)", min_value=0.0, value=float(cfg["cash_usd"]), step=500.0)

    st.divider()
    st.subheader("매일 08:00 자동 업데이트")
    use_0800_cache = st.checkbox("08:00 캐시 우선 로드", value=True)
    if st.button("지금 시세·수급 새로고침", type="primary", use_container_width=True):
        codes_list = st.session_state.holdings["종목코드"].dropna().astype(str).tolist()
        fresh = build_bundle(codes_list)
        save_cache(fresh)
        st.session_state.market_bundle = fresh
        st.success("최신 시세 및 외국인·기관/옵션 수급 갱신 완료")

# SLIDE 1: 입력 슬라이드 (PDF 출력 시 자동 숨김)
st.markdown(
    """
    <div class="ppt-slide no-print">
        <div class="ppt-header">
            <span class="ppt-brand">미래에셋증권 일산WM</span>
            <h1 class="ppt-title">WRAP 포트폴리오 입력 보드</h1>
            <span class="ppt-no">입력 전용 (인쇄 시 자동 제외)</span>
        </div>
        <div class="ppt-slide-inner">
            <strong>종목코드 · 매입가 · 편입비중(0%는 관심종목) 입력 — 종목명을 비워도 코드로 자동 조회됩니다.</strong>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

edited_df = st.data_editor(
    st.session_state.holdings,
    num_rows="dynamic",
    use_container_width=True,
    column_config={
        "종목코드": st.column_config.TextColumn("종목코드 (예: NVDA, 005930)", required=True),
        "종목명": st.column_config.TextColumn("종목명 (비워두면 자동조회)"),
        "매입가": st.column_config.NumberColumn("매입가", min_value=0.0, format="%.2f", required=True),
        "편입비중": st.column_config.NumberColumn("편입비중 (%)", min_value=0.0, max_value=100.0, format="%.2f", required=True),
    },
    key="holdings_editor",
)
st.session_state.holdings = edited_df

codes_list = [str(x).strip().upper() for x in edited_df["종목코드"].dropna().tolist() if str(x).strip()]
if "market_bundle" not in st.session_state:
    cached = load_cache(codes_list) if use_0800_cache else None
    if cached is not None:
        st.session_state.market_bundle = cached
    else:
        fresh = build_bundle(codes_list)
        save_cache(fresh)
        st.session_state.market_bundle = fresh

bundle = st.session_state.market_bundle

# 새로 추가된 코드가 캐시에 없으면 즉시 보충 조회
missing_codes = [c for c in codes_list if c not in bundle.get("stocks", {})]
if missing_codes:
    fresh = build_bundle(codes_list)
    save_cache(fresh)
    st.session_state.market_bundle = fresh
    bundle = fresh

cur_fx = float(bundle["cur_fx"]) if use_auto_fx else float(manual_cur_fx)
cash_usd_krw = cash_usd * cur_fx
total_cash_krw = cash_krw + cash_usd_krw

rows_table1 = []
rows_table2_us = []
rows_table3_kr = []

total_buy_amount_krw = 0.0
total_eval_amount_krw = 0.0
active_stock_count = 0

for _, r in edited_df.iterrows():
    code = str(r.get("종목코드", "")).strip().upper()
    raw_name = str(r.get("종목명") or "").strip()
    buy_price = float(r.get("매입가") or 0.0)
    buy_weight = float(r.get("편입비중") or 0.0)
    if not code or buy_price <= 0:
        continue

    info = bundle["stocks"].get(code, {})
    name = raw_name if (raw_name and raw_name.lower() != "none") else (info.get("auto_name") or code)
    is_kr = info.get("is_kr", is_korean_code(code))
    cur_price = float(info.get("cur_price") or buy_price)
    is_watchlist = buy_weight <= 0.0

    invested_krw = init_principal * (buy_weight / 100.0)

    if is_kr:
        qty = invested_krw / buy_price if buy_price > 0 else 0.0
        eval_krw = qty * cur_price
        ret_pct = ((cur_price - buy_price) / buy_price * 100.0) if buy_price > 0 else 0.0
    else:
        invested_usd = invested_krw / buy_fx if buy_fx > 0 else 0.0
        qty = invested_usd / buy_price if buy_price > 0 else 0.0
        eval_krw = (qty * cur_price) * cur_fx
        ret_pct = (
            ((eval_krw - invested_krw) / invested_krw * 100.0)
            if invested_krw > 0
            else (((cur_price * cur_fx) - (buy_price * buy_fx)) / (buy_price * buy_fx) * 100.0)
        )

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
            "현재평가액(원)": "-" if is_watchlist else f"{eval_krw:,.0f}원",
            "현재비중": "-" if is_watchlist else f"{cur_weight:.2f}%",
            "수익률": f"{ret_pct:+.2f}%",
        }
    )

    if not is_kr:
        rows_table2_us.append(
            {
                "종목명": f"{name} ({code})" + (" [관심]" if is_watchlist else ""),
                "수익률": f"{ret_pct:+.2f}%",
                "헤지펀드동향": info.get("hf_trend", "-"),
                "옵션동향": info.get("opt_trend", "-"),
                "매매시그널G": info.get("g_sig", "-"),
                "매매시그널I": info.get("inv_sig", "-"),
            }
        )
    else:
        kr_flow = info.get("kr_flow", {})
        rows_table3_kr.append(
            {
                "종목명": f"{name} ({code})" + (" [관심]" if is_watchlist else ""),
                "수익률": f"{ret_pct:+.2f}%",
                "외국인수급 (최근5일)": kr_flow.get("foreign", "-"),
                "기관수급 (최근5일)": kr_flow.get("institution", "-"),
                "사모펀드수급": kr_flow.get("private_fund", "-"),
            }
        )

sp_hist = bundle.get("sp_hist")
sp_ret_1y = 0.0
sp_ret_1y_krw = 0.0
if sp_hist is not None and not sp_hist.empty and "Close" in sp_hist.columns:
    sp_close = sp_hist["Close"].dropna()
    if len(sp_close) >= 2:
        sp_ret_1y = (float(sp_close.iloc[-1]) / float(sp_close.iloc[0]) - 1.0) * 100.0
        fx_hist = bundle.get("fx_hist")
        if fx_hist is not None and not fx_hist.empty and "Close" in fx_hist.columns:
            fx_close = fx_hist["Close"].dropna()
            if len(fx_close) >= 2:
                sp_ret_1y_krw = ((float(sp_close.iloc[-1]) * float(fx_close.iloc[-1])) / (float(sp_close.iloc[0]) * float(fx_close.iloc[0])) - 1.0) * 100.0

total_asset_eval = total_eval_amount_krw + total_cash_krw
total_portfolio_ret_pct = ((total_asset_eval - init_principal) / init_principal * 100.0) if init_principal > 0 else 0.0
stock_weight_pct = (total_eval_amount_krw / current_total_balance * 100.0) if current_total_balance > 0 else 0.0
cash_weight_pct = (total_cash_krw / current_total_balance * 100.0) if current_total_balance > 0 else 0.0
bm_ref = sp_ret_1y_krw if sp_ret_1y_krw != 0 else sp_ret_1y
vs_sp500_diff = total_portfolio_ret_pct - bm_ref

summary_line = (
    f"총 종목수: {active_stock_count}개 | 매입총액: {total_buy_amount_krw:,.0f}원 | "
    f"주식비중: {stock_weight_pct:.1f}% (현금 {cash_weight_pct:.1f}%) | "
    f"총평가액: {total_asset_eval:,.0f}원 | 총 수익률: {total_portfolio_ret_pct:+.2f}% | "
    f"벤치마크(S&P500) 대비: {vs_sp500_diff:+.2f}%p"
)

df1_out = pd.DataFrame(rows_table1)
df2_out = pd.DataFrame(rows_table2_us)
df3_out = pd.DataFrame(rows_table3_kr)

# 액션 바 (인쇄 시 제외)
act0, act1, act2, act3, act4 = st.columns([1.4, 1.8, 1, 1, 1])
with act0:
    if st.button("08:00 자동갱신 목록 저장", use_container_width=True):
        save_portfolio_config(
            {
                "init_principal": init_principal,
                "current_total_balance": current_total_balance,
                "buy_fx": buy_fx,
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
            background:#1E293B; color:#FFFFFF; font-weight:700; cursor:pointer;">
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
        f"- 적용 원/달러 환율: {cur_fx:,.2f}원\n"
        f"- 보유 현금: 원화 {cash_krw:,.0f}원 / 달러 ${cash_usd:,.2f} ({cash_usd_krw:,.0f}원)\n"
        f"- 데이터 기준시각: {bundle['updated_at']}\n"
    )
    body = urllib.parse.quote(mail_body_txt)
    mailto_url = f"mailto:{client_email}?subject={subject}&body={body}"
    st.markdown(
        f'<a class="no-print" href="{mailto_url}" style="display:block;text-align:center;padding:8px 12px;background:#FF6B00;color:#fff;font-weight:700;border-radius:8px;text-decoration:none;">메일 발송</a>',
        unsafe_allow_html=True,
    )
with act4:
    pptx_bytes = build_pptx_bytes(summary_line, df1_out, df2_out, df3_out)
    st.download_button(
        label="PPTX 저장",
        data=pptx_bytes,
        file_name="WRAP_포트폴리오_현황_미래에셋증권_일산WM.pptx",
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        use_container_width=True,
    )

# 결과 SLIDE 1: 표 1 및 하단 요약
st.markdown(
    f"""
    <div class="ppt-slide">
        <div class="ppt-header">
            <span class="ppt-brand">미래에셋증권 일산WM</span>
            <h2 class="ppt-title">WRAP 포트폴리오 현황 · 표 1 (전체 자산 현황)</h2>
            <span class="ppt-no">REPORT 01 / 03</span>
        </div>
        <div class="ppt-slide-inner">
            <strong>적용 환율: {cur_fx:,.2f}원/$ · 원화현금 {cash_krw:,.0f}원 · 달러현금 ${cash_usd:,.2f} ({cash_usd_krw:,.0f}원) · 업데이트: {bundle['updated_at']}</strong>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)
render_wm_table(df1_out)

m1, m2, m3, m4, m5, m6 = st.columns(6)
m1.metric("총 종목수", f"{active_stock_count}개")
m2.metric("매입총액", f"{total_buy_amount_krw:,.0f}원")
m3.metric("주식비중 / 현금비중", f"{stock_weight_pct:.1f}% / {cash_weight_pct:.1f}%")
m4.metric("총평가액", f"{total_asset_eval:,.0f}원")
m5.metric("총 수익률", f"{total_portfolio_ret_pct:+.2f}%")
m6.metric("벤치마크 대비(S&P500)", f"{vs_sp500_diff:+.2f}%p", delta=f"S&P500 {bm_ref:+.2f}%")

# 결과 SLIDE 2: 표 2(미국주식) 및 표 3(국내주식)
st.markdown(
    """
    <div class="ppt-slide">
        <div class="ppt-header">
            <span class="ppt-brand">미래에셋증권 일산WM</span>
            <h2 class="ppt-title">표 2 · 미국 주식 시그널 &amp; 표 3 · 국내 주식 수급동향</h2>
            <span class="ppt-no">REPORT 02 / 03</span>
        </div>
        <div class="ppt-slide-inner">
            <strong>미국 주식(기관/헤지펀드·옵션·매매시그널 G/I) 및 국내 주식(최근 5거래일 외국인·기관 누적 순매수)</strong>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)
st.markdown("#### 표 2 · 미국 주식 동향 및 매매시그널 (G / I)")
if not df2_out.empty:
    render_wm_table(df2_out)
else:
    st.info("등록된 미국 주식이 없습니다.")

st.markdown("#### 표 3 · 국내 주식 수급동향 (외국인 · 기관 · 사모펀드)")
if not df3_out.empty:
    render_wm_table(df3_out)
else:
    st.info("등록된 국내 주식이 없습니다.")

# 결과 SLIDE 3: 1년 주가 그래프 & 랩 vs S&P 500 비교 그래프
st.markdown(
    """
    <div class="ppt-slide">
        <div class="ppt-header">
            <span class="ppt-brand">미래에셋증권 일산WM</span>
            <h2 class="ppt-title">1년 주가 움직임 &amp; 랩 vs S&amp;P 500 수익률 비교</h2>
            <span class="ppt-no">REPORT 03 / 03</span>
        </div>
        <div class="ppt-slide-inner">
            <strong>종목별 1년 주가 추이(시작일=100) 및 편입비중 가중 랩 수익률 vs 벤치마크(S&amp;P 500)</strong>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

c_left, c_right = st.columns(2)
with c_left:
    fig_stocks = go.Figure()
    for code, info in bundle.get("stocks", {}).items():
        df = info.get("hist")
        if df is not None and not df.empty and "Close" in df.columns:
            s = df["Close"].dropna()
            if len(s) > 1:
                norm = (s / float(s.iloc[0])) * 100.0
                label = f"{info.get('auto_name', code)} ({code})"
                fig_stocks.add_trace(go.Scatter(x=norm.index, y=norm.values, mode="lines", name=label))
    fig_stocks.update_layout(
        title="종목별 1년 주가 움직임 (시작일=100)",
        height=370,
        hovermode="x unified",
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFF9F4",
    )
    st.plotly_chart(fig_stocks, use_container_width=True)

with c_right:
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
                    name="벤치마크 (S&P 500)",
                    line=dict(color="#64748B", width=2.5, dash="dash"),
                )
            )
    weighted_series = None
    total_w = 0.0
    for _, r in edited_df.iterrows():
        code = str(r.get("종목코드", "")).strip().upper()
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
                name="내 WRAP 포트폴리오",
                line=dict(color=ORANGE_MAIN, width=3),
            )
        )
    fig_bm.update_layout(
        title="랩 누적 수익률 vs S&P 500 (%)",
        height=370,
        hovermode="x unified",
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFF9F4",
    )
    st.plotly_chart(fig_bm, use_container_width=True)
