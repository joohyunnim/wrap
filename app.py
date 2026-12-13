import hmac
from io import BytesIO
import json
import os
import re
import urllib.parse
from google import genai
from google.genai import types
import numpy as np
import pandas as pd
from PIL import Image
import plotly.graph_objects as go
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt
import requests
import streamlit as st
import streamlit.components.v1 as components
from fetch_and_save_0800 import (
    CACHE_FILE,
    HEADERS,
    PORTFOLIO_FILE,
    US_KR_NAME_MAP,
    build_bundle,
    fetch_us_korean_name,
    is_korean_code,
    save_cache,
)

US_KR_NAME_MAP.update(
    {
        "GLW": "코닝",
        "APH": "암페놀",
        "TEL": "TE 커넥티비티",
        "CLS": "셀레스티카",
        "ONTO": "온투 이노베이션",
        "CAMT": "캠텍",
        "TER": "테라다인",
    }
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
        [data-testid="stAppViewContainer"] label,
        [data-testid="stAppViewContainer"] label p,
        [data-testid="stAppViewContainer"] [data-testid="stWidgetLabel"] p,
        [data-testid="stAppViewContainer"] .stCaption,
        [data-testid="stAppViewContainer"] .stCaption p,
        [data-testid="stAppViewContainer"] h1,
        [data-testid="stAppViewContainer"] h2,
        [data-testid="stAppViewContainer"] h3,
        [data-testid="stAppViewContainer"] h4 {{
            color: {NAVY} !important;
            font-weight: 700 !important;
            opacity: 1 !important;
        }}
        [data-testid="stAppViewContainer"] input {{
            background-color: #1E293B !important;
            color: #FFFFFF !important;
            -webkit-text-fill-color: #FFFFFF !important;
            font-weight: 600 !important;
        }}
        [data-testid="stAppViewContainer"] input::placeholder {{
            color: #CBD5E1 !important;
            -webkit-text-fill-color: #CBD5E1 !important;
            opacity: 1 !important;
        }}

        [data-testid="stSidebar"] {{
            background-color: #1E293B !important;
        }}
        [data-testid="stSidebar"] h1,
        [data-testid="stSidebar"] h2,
        [data-testid="stSidebar"] h3,
        [data-testid="stSidebar"] h4,
        [data-testid="stSidebar"] label,
        [data-testid="stSidebar"] label p,
        [data-testid="stSidebar"] p,
        [data-testid="stSidebar"] span {{
            color: #F8FAFC !important;
        }}

        .stButton > button, .stDownloadButton > button, [data-testid="stFormSubmitButton"] > button {{
            background-color: #0F172A !important;
            color: #FFFFFF !important;
            border: 1px solid #334155 !important;
            font-weight: 700 !important;
            border-radius: 8px !important;
        }}
        .stButton > button:hover, .stDownloadButton > button:hover, [data-testid="stFormSubmitButton"] > button:hover {{
            background-color: {ORANGE_MAIN} !important;
            border-color: {ORANGE_MAIN} !important;
            color: #FFFFFF !important;
        }}

        [data-testid="stForm"], [data-testid="stExpander"] {{
            background: #FFFFFF !important;
            border: 1.5px solid #FDBA74 !important;
            border-radius: 12px !important;
            padding: 12px !important;
            margin-bottom: 14px;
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
            gap: 8px;
            flex-wrap: wrap;
        }}
        .ppt-brand {{
            font-size: 0.85rem;
            font-weight: 800;
            color: #FFFFFF !important;
            background: rgba(15, 23, 42, 0.35);
            padding: 4px 12px;
            border-radius: 6px;
            white-space: nowrap;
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
            white-space: nowrap;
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
            -webkit-overflow-scrolling: touch;
            background: #FFFFFF;
            border-radius: 12px;
            border: 1.5px solid #FDBA74;
            margin-bottom: 16px;
            box-shadow: 0 3px 10px rgba(15, 23, 42, 0.05);
        }}
        table.wm-table {{
            width: max-content;
            min-width: 100%;
            table-layout: auto;
            border-collapse: collapse;
            font-size: 0.9rem;
            color: {NAVY} !important;
        }}
        table.wm-table thead tr {{
            background: {NAVY} !important;
        }}
        table.wm-table th {{
            color: #FFFFFF !important;
            padding: 11px 14px;
            font-weight: 700;
            text-align: center;
            border-bottom: 3px solid {ORANGE_MAIN};
            white-space: nowrap;
        }}
        table.wm-table td {{
            color: {NAVY} !important;
            padding: 10px 14px;
            border-bottom: 1px solid #E2E8F0;
            text-align: center;
            vertical-align: middle;
            white-space: nowrap;
            line-height: 1.35;
        }}
        table.wm-table tbody tr:nth-child(even) {{
            background: #FFF9F5;
        }}
        .pos-ret {{ color: #DC2626 !important; font-weight: 800; }}
        .neg-ret {{ color: #2563EB !important; font-weight: 800; }}
        .sig-buy {{ color: #DC2626 !important; font-weight: 800; }}
        .sig-sell {{ color: #2563EB !important; font-weight: 800; }}
        .sub-ret {{ display: inline-block; font-size: 0.78rem; color: #475569 !important; font-weight: 600; margin-left: 4px; white-space: nowrap; }}

        .kpi-grid {{
            display: grid;
            grid-template-columns: repeat(6, minmax(150px, 1fr));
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
            white-space: nowrap;
        }}
        .kpi-val {{
            font-size: 1.08rem;
            font-weight: 800;
            color: {NAVY} !important;
            white-space: nowrap;
        }}
        .kpi-sub {{
            font-size: 0.76rem;
            font-weight: 700;
            color: #64748B !important;
            margin-top: 3px;
            white-space: nowrap;
        }}

        @media (max-width: 768px) {{
            .ppt-slide {{
                padding: 14px 16px;
                margin: 14px 0 10px 0;
            }}
            .ppt-title {{
                font-size: 1.08rem;
            }}
            .ppt-slide-sub {{
                font-size: 0.82rem;
                padding: 8px 12px;
            }}
            table.wm-table th, table.wm-table td {{
                padding: 9px 10px;
                font-size: 0.82rem;
            }}
            .kpi-grid {{
                grid-template-columns: repeat(2, minmax(140px, 1fr));
            }}
            .kpi-val {{
                font-size: 0.98rem;
            }}
        }}

        @media print {{
            @page {{ size: landscape; margin: 8mm; }}
            [data-testid="stSidebar"], .no-print, [data-testid="stForm"], [data-testid="stExpander"], button {{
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


# ---------------- 보안 잠금 게이트 (비밀번호 인증 전 모든 실행 차단) ----------------
def get_app_password() -> str:
    try:
        if "APP_PASSWORD" in st.secrets:
            return str(st.secrets["APP_PASSWORD"]).strip()
    except Exception:
        pass
    return os.environ.get("APP_PASSWORD", "").strip()


def require_password_gate():
    app_pw = get_app_password()
    if not app_pw:
        st.markdown(
            """
            <div class="ppt-slide">
                <div class="ppt-header">
                    <span class="ppt-brand">미래에셋증권 일산WM</span>
                    <h2 class="ppt-title">🔒 보안 비밀번호 초기 설정 필요</h2>
                    <span class="ppt-no">SECURITY</span>
                </div>
                <div class="ppt-slide-sub">
                    Streamlit 우측 하단 Manage app → Settings → Secrets에 <b>APP_PASSWORD = "원하는비밀번호"</b>를 등록해 주세요.
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.stop()

    if st.session_state.get("authenticated", False):
        return

    _, center_col, _ = st.columns([1, 1.4, 1])
    with center_col:
        st.markdown(
            """
            <div class="ppt-slide">
                <div class="ppt-header">
                    <span class="ppt-brand">미래에셋증권 일산WM</span>
                    <h2 class="ppt-title">🔒 WRAP 포트폴리오 보드</h2>
                    <span class="ppt-no">AUTHORIZED ONLY</span>
                </div>
                <div class="ppt-slide-sub">
                    승인된 관리자 전용 화면입니다. 접속 비밀번호를 입력해 주세요.
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        with st.form("login_gate_form"):
            pw_input = st.text_input("🔑 접속 비밀번호", type="password", placeholder="비밀번호 입력 후 엔터")
            login_btn = st.form_submit_button("🔓 잠금 해제", use_container_width=True)
            if login_btn:
                if hmac.compare_digest(pw_input.strip(), app_pw):
                    st.session_state.authenticated = True
                    st.rerun()
                else:
                    st.error("비밀번호가 일치하지 않습니다.")
    st.stop()


require_password_gate()
# ----------------------------------------------------------------------------------


def search_naver_code_by_name(stock_name: str) -> str:
    q = re.sub(r"\(USD\)|\(원\)|\[.*?\]", "", str(stock_name)).strip()
    if not q:
        return ""

    q_compact = re.sub(r"\s+", "", q)
    for k_ticker, v_kor in US_KR_NAME_MAP.items():
        v_compact = re.sub(r"\s+", "", v_kor)
        if q_compact == v_compact or (len(q_compact) >= 2 and q_compact in v_compact):
            return k_ticker

    try:
        ac_url = f"https://ac.stock.naver.com/ac?q={urllib.parse.quote(q)}&target=stock"
        r = requests.get(ac_url, headers=HEADERS, timeout=4)
        if r.status_code == 200:
            items = r.json().get("items", [])
            if items:
                return str(items[0].get("code") or "").strip().upper()
    except Exception:
        pass
    return ""


def get_gemini_api_key() -> str:
    try:
        if "GEMINI_API_KEY" in st.secrets:
            return str(st.secrets["GEMINI_API_KEY"]).strip()
    except Exception:
        pass
    return os.environ.get("GEMINI_API_KEY", "").strip()


def analyze_balance_image_with_gemini(image_bytes: bytes, crop_top_pii: bool = True, api_key: str = "") -> dict:
    pil_img = Image.open(BytesIO(image_bytes)).convert("RGB")
    w, h = pil_img.size

    if crop_top_pii and h > 400:
        pil_img = pil_img.crop((0, int(h * 0.14), w, h))

    max_dim = 1800
    if max(pil_img.size) > max_dim:
        pil_img.thumbnail((max_dim, max_dim), Image.Resampling.LANCZOS)

    buf = BytesIO()
    pil_img.save(buf, format="JPEG", quality=90)
    pil_img.close()
    clean_bytes = buf.getvalue()
    buf.close()

    client = genai.Client(api_key=api_key)
    prompt = """
당신은 미래에셋증권 자산관리(WM) 잔고 화면 정밀 판독 AI입니다.
첨부된 잔고 사진에서 아래 규칙을 엄격히 지켜 JSON만 출력하세요. 고객 이름이나 계좌번호 전체는 절대 출력하지 마세요.

1. 상단 계좌 요약 표가 있다면:
   - 비고란에 '랩' 또는 'Wrap' 또는 'Premier Global'이 적힌 계좌의 평가금액(원)을 `wrap_total_krw`에 넣으세요. 만약 랩 계좌가 따로 없으면 전체 합계 평가금액을 넣으세요.
   - 원화 D+2예수금이 있으면 `cash_krw`에 넣으세요.
2. 하단 보유종목 표에서 각 행을 읽으세요:
   - 종목명이 '미국달러(USD)' 또는 '외화예수금'처럼 현금성 달러 잔고인 행은 주식 목록(`holdings`)에 절대 넣지 말고, 그 잔고 숫자를 `cash_usd`에 넣으세요!
   - 수익률이나 평가금액이 아니라 반드시 **잔고(보유수량)**와 **매입단가(매입가)** 열의 숫자를 정확히 읽으세요.
   - 미국주식이면 정확한 미국 티커(예: 코히어런트->COHR, 크라우드스트라이크->CRWD, 코어위브->CRWV, 포티넷->FTNT, 코닝->GLW, 마이크론 테크놀로지->MU, 엔비디아->NVDA)를 `ticker`에 넣으세요.
   - 국내주식/국내ETF면 6자리 숫자 종목코드(알고 있는 경우)를 넣고, 확실치 않으면 `ticker`를 빈 문자열("")로 두고 `name`에 화면의 정확한 한글 종목명을 적으세요.
   - 일반 장내주식/ETF가 아닌 장외 수익증권(예: '...증권자투자신탁...')이면 `is_fund`를 true로 표시하세요.
   - 해당 행이 랩(WRAP) 계좌 소속인지 판단하여 `is_wrap_account`를 true/false로 표시하세요. (계좌 구분이 없으면 모두 true)

출력 JSON 형식:
{
  "wrap_total_krw": 0,
  "cash_krw": 0,
  "cash_usd": 0,
  "holdings": [
    {
      "ticker": "COHR",
      "name": "코히어런트",
      "buy_price": 300.79,
      "qty": 361,
      "is_wrap_account": true,
      "is_fund": false
    }
  ]
}
"""
    # 최신 지원 모델 우선 호출 + 버전 변경 시 예비 모델 자동 순회
    resp = None
    last_err = None
    candidate_models = [
        "gemini-3.5-flash-lite",
        "gemini-3-flash-preview",
        "gemini-2.5-flash-lite",
        "gemini-2.5-flash",
    ]
    for model_name in candidate_models:
        try:
            resp = client.models.generate_content(
                model=model_name,
                contents=[
                    types.Part.from_bytes(data=clean_bytes, mime_type="image/jpeg"),
                    prompt,
                ],
                config=types.GenerateContentConfig(
                    temperature=0.0,
                    response_mime_type="application/json",
                ),
            )
            break
        except Exception as e:
            last_err = e

    if resp is None:
        raise last_err

    raw_txt = resp.text.strip()
    if raw_txt.startswith("```"):
        raw_txt = re.sub(r"^```(?:json)?|```$", "", raw_txt, flags=re.MULTILINE).strip()

    parsed = json.loads(raw_txt)
    rows = []
    for item in parsed.get("holdings", []):
        tk = str(item.get("ticker") or "").strip().upper()
        nm = str(item.get("name") or "").strip()
        is_fund = bool(item.get("is_fund", False))
        is_wrap = bool(item.get("is_wrap_account", True))
        buy_p = float(item.get("buy_price") or 0.0)
        qty_v = float(item.get("qty") or 0.0)

        if not tk and nm and not is_fund:
            tk = search_naver_code_by_name(nm)

        auto_select = bool(tk) and not is_fund and is_wrap

        rows.append(
            {
                "선택": auto_select,
                "구분": "WRAP계좌" if is_wrap else ("타계좌(펀드)" if is_fund else "타계좌"),
                "종목코드": tk if tk else "코드미상(직접입력)",
                "인식종목명": nm,
                "매입가": round(buy_p, 2),
                "보유수량": round(qty_v, 2),
            }
        )

    return {
        "rows": rows,
        "wrap_total_krw": float(parsed.get("wrap_total_krw") or 0.0),
        "cash_krw": float(parsed.get("cash_krw") or 0.0),
        "cash_usd": float(parsed.get("cash_usd") or 0.0),
    }


def merge_multiple_vision_results(results: list[dict], image_count: int) -> dict:
    """여러 장의 캡처 사진 인식 결과를 병합하고 스크롤 중복 종목을 제거합니다."""
    merged_map = {}
    merged_order = []
    wrap_total_krw = 0.0
    cash_krw = 0.0
    cash_usd = 0.0

    for res in results:
        if res.get("wrap_total_krw", 0.0) > 0:
            wrap_total_krw = max(wrap_total_krw, float(res["wrap_total_krw"]))
        if res.get("cash_krw", 0.0) > 0:
            cash_krw = max(cash_krw, float(res["cash_krw"]))
        if res.get("cash_usd", 0.0) > 0:
            cash_usd = max(cash_usd, float(res["cash_usd"]))

        for r in res.get("rows", []):
            code_val = str(r.get("종목코드") or "").strip().upper()
            name_val = re.sub(r"\s+", "", str(r.get("인식종목명") or ""))
            acct_val = str(r.get("구분") or "")

            if code_val and "코드미상" not in code_val:
                dedup_key = (acct_val, "CODE", code_val)
            else:
                dedup_key = (acct_val, "NAME", name_val)

            if dedup_key not in merged_map:
                merged_order.append(dedup_key)
            merged_map[dedup_key] = r

    dedup_rows = [merged_map[k] for k in merged_order]
    return {
        "rows": dedup_rows,
        "wrap_total_krw": wrap_total_krw,
        "cash_krw": cash_krw,
        "cash_usd": cash_usd,
        "image_count": image_count,
    }


def render_wm_table(df: pd.DataFrame):
    if df is None or df.empty:
        return
    parts = ["<div class='wm-table-wrap'><table class='wm-table'><thead><tr>"]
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
            elif "매매시그널" in col:
                if "매수" in val:
                    cls = "sig-buy"
                elif "매도" in val or "축소" in val or "경계" in val:
                    cls = "sig-sell"
            parts.append(f"<td class='{cls}'>{val}</td>")
        parts.append("</tr>")
    parts.append("</tbody></table></div>")
    st.markdown("".join(parts), unsafe_allow_html=True)


def normalize_holdings_df(raw_list: list[dict]) -> pd.DataFrame:
    cleaned = []
    for item in raw_list:
        code = str(item.get("종목코드") or "").strip().upper()
        if not code or "코드미상" in code or bool(item.get("삭제", False)):
            continue
        buy_p = float(item.get("매입가") or 0.0)
        qty_val = item.get("보유수량", item.get("수량", 0))
        cleaned.append(
            {
                "종목코드": code,
                "매입가": buy_p,
                "보유수량": float(qty_val or 0.0),
            }
        )
    df = pd.DataFrame(cleaned, columns=["종목코드", "매입가", "보유수량"])
    df.insert(0, "순번", range(1, len(df) + 1))
    df["삭제"] = False
    return df


def load_portfolio_config():
    if os.path.exists(PORTFOLIO_FILE):
        try:
            with open(PORTFOLIO_FILE, "r", encoding="utf-8") as f:
                cfg = json.load(f)
            holdings = cfg.get("holdings", [])
            if holdings and "보유수량" in holdings[0]:
                return cfg
        except Exception:
            pass
    return {
        "current_total_balance": 120_000_000.0,
        "apply_fx_diff": False,
        "buy_fx": 1415.0,
        "cash_krw": 12_000_000.0,
        "cash_usd": 5_000.0,
        "holdings": [
            {"종목코드": "NVDA", "매입가": 120.0, "보유수량": 150.0},
            {"종목코드": "MU", "매입가": 98.0, "보유수량": 160.0},
            {"종목코드": "005930", "매입가": 58000.0, "보유수량": 300.0},
            {"종목코드": "000660", "매입가": 175000.0, "보유수량": 100.0},
            {"종목코드": "ANET", "매입가": 95.0, "보유수량": 0.0},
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
        if raw.get("schema_ver") != 4:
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
            "schema_ver": 4,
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

    s2 = add_orange_slide("미국 주식 수급·옵션 시그널 & 국내 주식 수급·기술적 시그널", "2/2")
    add_df_table(s2, df2, top_in=1.15, max_rows=5)
    add_df_table(s2, df3, top_in=4.35, max_rows=5)

    out = BytesIO()
    prs.save(out)
    return out.getvalue()


cfg = load_portfolio_config()
if "holdings_df" not in st.session_state:
    st.session_state.holdings_df = normalize_holdings_df(cfg["holdings"])
if "editor_ver" not in st.session_state:
    st.session_state.editor_ver = 0
if "vision_result" not in st.session_state:
    st.session_state.vision_result = None
if "ocr_override_total" not in st.session_state:
    st.session_state.ocr_override_total = None
if "ocr_override_cash_krw" not in st.session_state:
    st.session_state.ocr_override_cash_krw = None
if "ocr_override_cash_usd" not in st.session_state:
    st.session_state.ocr_override_cash_usd = None

default_total_val = (
    st.session_state.ocr_override_total
    if st.session_state.ocr_override_total is not None
    else float(cfg.get("current_total_balance", 120_000_000.0))
)
default_cash_krw = (
    st.session_state.ocr_override_cash_krw
    if st.session_state.ocr_override_cash_krw is not None
    else float(cfg.get("cash_krw", 12_000_000.0))
)
default_cash_usd = (
    st.session_state.ocr_override_cash_usd
    if st.session_state.ocr_override_cash_usd is not None
    else float(cfg.get("cash_usd", 5_000.0))
)

with st.sidebar:
    st.markdown("### 🍊 미래에셋증권 일산WM 설정")
    use_auto_total = st.checkbox(
        "현재 총잔고 자동 합산 (주식평가액 + 현금)",
        value=False,
        help="체크하면 종목 평가금액과 보유 원화·달러 현금을 더한 금액을 현재 총잔고로 자동 설정합니다.",
    )
    manual_total_balance = st.number_input(
        "현재 총잔고 직접 입력 (원)",
        min_value=0.0,
        value=default_total_val,
        step=1_000_000.0,
        disabled=use_auto_total,
    )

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
    cash_krw = st.number_input("원화 현금 (원)", min_value=0.0, value=default_cash_krw, step=500_000.0)
    cash_usd = st.number_input("달러 현금 ($)", min_value=0.0, value=default_cash_usd, step=500.0)

    st.divider()
    if st.button("🔄 지금 시세·수급 즉시 새로고침", use_container_width=True):
        codes_now = st.session_state.holdings_df["종목코드"].dropna().astype(str).tolist()
        fresh = build_bundle(codes_now)
        save_cache(fresh)
        st.session_state.market_bundle = fresh
        st.success("실시간 시세·종목명·기술적 시그널 갱신 완료!")

    if st.button("🔒 잠금(로그아웃)", use_container_width=True):
        st.session_state.authenticated = False
        st.rerun()

st.markdown(
    """
    <div class="ppt-slide no-print">
        <div class="ppt-header">
            <span class="ppt-brand">미래에셋증권 일산WM</span>
            <h1 class="ppt-title">WRAP 포트폴리오 입력 보드</h1>
            <span class="ppt-no">입력창 (PDF 인쇄 시 자동 숨김)</span>
        </div>
        <div class="ppt-slide-sub">
            잔고 사진을 여러 장 올리면 AI가 종목·매입가·수량·달러예수금을 자동 분리·병합해 휙 채워줍니다. (보유수량 0 = 관심종목)
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

with st.expander("📷 고객 잔고 사진 · 캡처로 한 번에 자동 입력하기 (여러 장 동시 업로드 가능)", expanded=True):
    st.caption("🔒 보안 안내: 업로드된 사진은 서버나 GitHub에 절대 저장되지 않으며 메모리에서 숫자만 추출한 즉시 파기됩니다.")
    secret_key = get_gemini_api_key()
    temp_key = ""
    if not secret_key:
        temp_key = st.text_input(
            "🔑 Gemini API Key 입력 (Streamlit Secrets에 GEMINI_API_KEY를 등록하면 이 칸은 자동으로 사라집니다)",
            type="password",
            placeholder="AIza...",
        )
    effective_api_key = secret_key or temp_key

    c_opt1, c_opt2 = st.columns([2.2, 1.8])
    with c_opt1:
        uploaded_bals = st.file_uploader(
            "미래에셋 잔고 화면 사진 또는 캡처 업로드 (여러 장 선택 가능 · JPG, PNG)",
            type=["png", "jpg", "jpeg"],
            accept_multiple_files=True,
            key="balance_vision_uploader_multi",
        )
    with c_opt2:
        crop_pii = st.checkbox(
            "🛡️ 상단 고객 인적사항(성명·생년월일) 자동 가림 처리 후 분석",
            value=True,
            help="체크 시 사진 상단 14% 고객정보 영역을 메모리에서 먼저 잘라낸 뒤 표 숫자만 판독합니다.",
        )
        btn_label = (
            f"⚡ 선택된 사진 {len(uploaded_bals)}장에서 잔고 데이터 즉시 추출"
            if uploaded_bals
            else "⚡ 사진에서 잔고 데이터 즉시 추출"
        )
        analyze_btn = st.button(btn_label, use_container_width=True)

    if analyze_btn:
        if not uploaded_bals:
            st.warning("먼저 잔고 사진이나 캡처 이미지를 1장 이상 업로드해 주세요.")
        elif not effective_api_key:
            st.error("먼저 Gemini API Key를 입력하거나 Streamlit Settings -> Secrets에 GEMINI_API_KEY를 등록해 주세요.")
        else:
            total_imgs = len(uploaded_bals)
            prog_bar = st.progress(0, text=f"총 {total_imgs}장의 사진을 분석 준비 중입니다...")
            partial_results = []
            failed_files = []

            for idx, up_file in enumerate(uploaded_bals, start=1):
                prog_bar.progress(
                    (idx - 1) / total_imgs,
                    text=f"({idx}/{total_imgs}) '{up_file.name}' 에서 WRAP 종목·매입가·수량 정밀 추출 중...",
                )
                try:
                    raw_bytes = up_file.getvalue()
                    single_res = analyze_balance_image_with_gemini(
                        raw_bytes, crop_top_pii=crop_pii, api_key=effective_api_key
                    )
                    partial_results.append(single_res)
                except Exception as e:
                    failed_files.append(f"{up_file.name} ({e})")

            prog_bar.progress(1.0, text=f"총 {total_imgs}장 분석 및 중복 종목 병합 완료!")
            prog_bar.empty()

            if failed_files:
                st.error("일부 사진 분석 중 오류가 발생했습니다:\n- " + "\n- ".join(failed_files))

            if partial_results:
                st.session_state.vision_result = merge_multiple_vision_results(
                    partial_results, image_count=len(partial_results)
                )

    if st.session_state.vision_result is not None:
        vres = st.session_state.vision_result
        img_cnt = vres.get("image_count", 1)
        if vres["rows"]:
            st.success(
                f"✅ 사진 {img_cnt}장에서 총 {len(vres['rows'])}개 항목 통합 판독 완료! "
                f"(스크롤 중복 종목은 자동 제거되었고, WRAP 종목 체크 및 달러예수금 분리가 완료되었습니다.)"
            )
            v_df = pd.DataFrame(vres["rows"])
            edited_v = st.data_editor(
                v_df,
                hide_index=True,
                num_rows="dynamic",
                use_container_width=True,
                column_config={
                    "선택": st.column_config.CheckboxColumn("반영", width="small"),
                    "구분": st.column_config.TextColumn("계좌구분", disabled=True, width="small"),
                    "종목코드": st.column_config.TextColumn("종목코드 (수정가능)"),
                    "인식종목명": st.column_config.TextColumn("사진 종목명", disabled=True),
                    "매입가": st.column_config.NumberColumn("매입가", min_value=0.0, format="%.2f"),
                    "보유수량": st.column_config.NumberColumn("보유수량", min_value=0.0, format="%.2f"),
                },
                key="vision_preview_editor",
            )

            badge_parts = []
            if vres["wrap_total_krw"] > 0:
                badge_parts.append(f"인식된 WRAP 총잔고: **{vres['wrap_total_krw']:,.0f}원**")
            if vres["cash_usd"] > 0:
                badge_parts.append(f"자동 분리된 달러현금: **${vres['cash_usd']:,.2f}**")
            if vres["cash_krw"] > 0:
                badge_parts.append(f"원화예수금: **{vres['cash_krw']:,.0f}원**")
            if badge_parts:
                st.info("  |  ".join(badge_parts))

            vb1, vb2, vb3 = st.columns([1.6, 1.4, 1.0])
            with vb1:
                if st.button("✅ 체크된 종목 + 총잔고·현금 한 번에 휙 반영하기", use_container_width=True):
                    sel = edited_v[edited_v["선택"] == True][["종목코드", "매입가", "보유수량"]].to_dict(orient="records")
                    if sel:
                        st.session_state.holdings_df = normalize_holdings_df(sel)
                        if vres["wrap_total_krw"] > 0:
                            st.session_state.ocr_override_total = vres["wrap_total_krw"]
                        if vres["cash_usd"] > 0:
                            st.session_state.ocr_override_cash_usd = vres["cash_usd"]
                        if vres["cash_krw"] > 0:
                            st.session_state.ocr_override_cash_krw = vres["cash_krw"]
                        st.session_state.vision_result = None
                        st.session_state.editor_ver += 1
                        st.rerun()
            with vb2:
                if st.button("➕ 기존 표 아래에 체크 종목만 추가하기", use_container_width=True):
                    sel = edited_v[edited_v["선택"] == True][["종목코드", "매입가", "보유수량"]].to_dict(orient="records")
                    if sel:
                        cur_rec = st.session_state.holdings_df[["종목코드", "매입가", "보유수량"]].to_dict(orient="records")
                        existing_codes = {str(x.get("종목코드") or "").strip().upper() for x in cur_rec}
                        for item in sel:
                            c_up = str(item.get("종목코드") or "").strip().upper()
                            if c_up in existing_codes:
                                cur_rec = [x if str(x.get("종목코드") or "").strip().upper() != c_up else item for x in cur_rec]
                            else:
                                cur_rec.append(item)
                                existing_codes.add(c_up)
                        st.session_state.holdings_df = normalize_holdings_df(cur_rec)
                        st.session_state.vision_result = None
                        st.session_state.editor_ver += 1
                        st.rerun()
            with vb3:
                if st.button("🗑️ 인식 결과 닫기", use_container_width=True):
                    st.session_state.vision_result = None
                    st.rerun()
        else:
            st.warning("업로드된 사진에서 인식된 보유종목 행이 없습니다. 표 영역이 잘 보이도록 캡처해 다시 시도해 주세요.")

with st.form("quick_add_form", clear_on_submit=True):
    q1, q2, q3, q4 = st.columns([2.2, 1.8, 1.8, 1.4])
    with q1:
        new_code = st.text_input("➕ 새 종목코드", placeholder="예: CRWV, GLW, MU, 005930")
    with q2:
        new_price = st.number_input("매입가 ($ 또는 원)", min_value=0.0, value=0.0, step=1.0, format="%.2f")
    with q3:
        new_qty = st.number_input("보유수량 (주 · 관심종목은 0)", min_value=0.0, value=10.0, step=1.0, format="%.2f")
    with q4:
        st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
        add_submitted = st.form_submit_button("➕ 종목 바로 추가", use_container_width=True)

    if add_submitted:
        c_clean = new_code.strip().upper()
        if not c_clean or new_price <= 0:
            st.warning("종목코드와 0보다 큰 매입가를 입력해 주세요.")
        else:
            cur_records = st.session_state.holdings_df[["종목코드", "매입가", "보유수량"]].to_dict(orient="records")
            cur_records.append({"종목코드": c_clean, "매입가": float(new_price), "보유수량": float(new_qty)})
            st.session_state.holdings_df = normalize_holdings_df(cur_records)
            st.session_state.editor_ver += 1
            st.rerun()

with st.form("edit_table_form"):
    edited_in_form = st.data_editor(
        st.session_state.holdings_df,
        hide_index=True,
        num_rows="fixed",
        use_container_width=True,
        disabled=["순번"],
        column_config={
            "순번": st.column_config.NumberColumn("No.", width="small"),
            "종목코드": st.column_config.TextColumn("종목코드 (예: NVDA, MU, GLW, 005930)", required=True),
            "매입가": st.column_config.NumberColumn("매입가 ($ 또는 원)", min_value=0.0, format="%.2f", required=True),
            "보유수량": st.column_config.NumberColumn("보유수량 (주 · 0=관심종목)", min_value=0.0, format="%.2f", required=True),
            "삭제": st.column_config.CheckboxColumn("삭제 선택", default=False, width="small"),
        },
        key=f"holdings_table_v7_{st.session_state.editor_ver}",
    )
    f_col1, f_col2 = st.columns([4, 1.5])
    with f_col1:
        st.caption("💡 표에서 매입가·보유수량을 고치거나 '삭제 선택' 체크 후 오른쪽 버튼을 한 번만 누르면 총잔고 대비 비중이 자동 재계산됩니다.")
    with f_col2:
        apply_edits = st.form_submit_button("✅ 수정·삭제 한 번에 반영", use_container_width=True)

    if apply_edits:
        updated_records = edited_in_form.to_dict(orient="records")
        st.session_state.holdings_df = normalize_holdings_df(updated_records)
        st.session_state.editor_ver += 1
        st.rerun()

active_df = st.session_state.holdings_df
codes_list = [str(x).strip().upper() for x in active_df["종목코드"].dropna().tolist() if str(x).strip()]

if (
    "market_bundle" not in st.session_state
    or st.session_state.market_bundle.get("schema_ver") != 4
):
    cached = load_cache(codes_list)
    if cached is not None:
        st.session_state.market_bundle = cached
    else:
        with st.spinner("실시간 주가·한글 종목명·Investing.com 기술적 시그널을 불러오는 중입니다..."):
            fresh = build_bundle(codes_list)
            save_cache(fresh)
            st.session_state.market_bundle = fresh

bundle = st.session_state.market_bundle
missing_codes = [c for c in codes_list if c not in bundle.get("stocks", {})]
if missing_codes:
    with st.spinner(f"신규 종목({', '.join(missing_codes)}) 실시간 시세 및 기술적 시그널 조회 중..."):
        fresh = build_bundle(codes_list)
        save_cache(fresh)
        st.session_state.market_bundle = fresh
        bundle = fresh

cur_fx = float(bundle["cur_fx"]) if use_auto_fx else float(manual_cur_fx)
effective_buy_fx = float(buy_fx_input) if apply_fx_diff else cur_fx
cash_usd_krw = cash_usd * cur_fx
total_cash_krw = cash_krw + cash_usd_krw

calc_items = []
total_buy_amount_krw = 0.0
total_eval_amount_krw = 0.0
active_stock_count = 0

for _, r in active_df.iterrows():
    no_num = int(r.get("순번") or 0)
    code = str(r.get("종목코드") or "").strip().upper()
    buy_price = float(r.get("매입가") or 0.0)
    qty = float(r.get("보유수량") or 0.0)
    if not code or buy_price <= 0:
        continue

    info = bundle["stocks"].get(code, {})
    is_kr = info.get("is_kr", is_korean_code(code))
    name = US_KR_NAME_MAP.get(code) or info.get("auto_name") or (fetch_us_korean_name(code) if not is_kr else code)

    cur_price = float(info.get("cur_price") or 0.0)
    if cur_price <= 0:
        cur_price = buy_price

    is_watchlist = qty <= 0.0
    local_ret_pct = ((cur_price - buy_price) / buy_price) * 100.0

    if is_kr:
        invested_krw = buy_price * qty
        eval_krw = cur_price * qty
        final_ret_pct = local_ret_pct
        ret_display = f"{final_ret_pct:+.2f}%"
    else:
        invested_krw = (buy_price * qty) * effective_buy_fx
        eval_krw = (cur_price * qty) * cur_fx
        final_ret_pct = (((cur_price * cur_fx) / (buy_price * effective_buy_fx)) - 1.0) * 100.0
        if apply_fx_diff and abs(final_ret_pct - local_ret_pct) > 0.01:
            ret_display = f"{final_ret_pct:+.2f}%<span class='sub-ret'>(달러주가 {local_ret_pct:+.2f}%)</span>"
        else:
            ret_display = f"{local_ret_pct:+.2f}%"

    if not is_watchlist:
        active_stock_count += 1
        total_buy_amount_krw += invested_krw
        total_eval_amount_krw += eval_krw

    calc_items.append(
        {
            "no_num": no_num,
            "code": code,
            "name": name,
            "is_kr": is_kr,
            "is_watchlist": is_watchlist,
            "buy_price": buy_price,
            "qty": qty,
            "cur_price": cur_price,
            "invested_krw": invested_krw,
            "eval_krw": eval_krw,
            "local_ret_pct": local_ret_pct,
            "ret_display": ret_display,
            "info": info,
        }
    )

total_asset_eval = total_eval_amount_krw + total_cash_krw
current_total_balance = total_asset_eval if use_auto_total else manual_total_balance
denom_balance = current_total_balance if current_total_balance > 0 else max(total_asset_eval, 1.0)

rows_table1 = []
rows_table2_us = []
rows_table3_kr = []
chart_items = []

for it in calc_items:
    is_w = it["is_watchlist"]
    is_kr = it["is_kr"]
    buy_weight_auto = (it["invested_krw"] / denom_balance * 100.0) if not is_w else 0.0
    cur_weight_auto = (it["eval_krw"] / denom_balance * 100.0) if not is_w else 0.0
    qty_str = "관심(0주)" if is_w else (f"{it['qty']:,.0f}주" if it["qty"].is_integer() else f"{it['qty']:,.2f}주")

    rows_table1.append(
        {
            "No.": f"{it['no_num']}",
            "구분": "관심종목" if is_w else ("국내주식" if is_kr else "미국주식"),
            "종목명": f"{it['name']} ({it['code']})",
            "보유수량": qty_str,
            "매입가": f"{it['buy_price']:,.0f}원" if is_kr else f"${it['buy_price']:,.2f}",
            "매입비중": "관심(0%)" if is_w else f"{buy_weight_auto:.2f}%",
            "현재가": f"{it['cur_price']:,.0f}원" if is_kr else f"${it['cur_price']:,.2f}",
            "현재평가액": "-" if is_w else f"{it['eval_krw']:,.0f}원",
            "현재비중": "-" if is_w else f"{cur_weight_auto:.2f}%",
            "수익률": it["ret_display"],
        }
    )

    info = it["info"]
    if not is_kr:
        rows_table2_us.append(
            {
                "종목명": f"{it['name']} ({it['code']})" + (" [관심]" if is_w else ""),
                "수익률": it["ret_display"],
                "헤지펀드·기관 수급동향": info.get("hf_trend", "-"),
                "옵션 수급동향 (PCR·Wall)": info.get("opt_trend", "-"),
                "매매시그널G": str(info.get("g_sig", "-")).replace("G-", ""),
                "매매시그널I (Investing 기술적)": info.get("inv_sig", "-"),
            }
        )
    else:
        kr_flow = info.get("kr_flow", {})
        rows_table3_kr.append(
            {
                "종목명": f"{it['name']} ({it['code']})" + (" [관심]" if is_w else ""),
                "수익률": it["ret_display"],
                "외국인 수급 (최근5일)": kr_flow.get("foreign", "-"),
                "기관 수급 (최근5일)": kr_flow.get("institution", "-"),
                "매매시그널I (Investing 기술적)": info.get("inv_sig", "중립"),
            }
        )

    chart_items.append(
        {
            "code": it["code"],
            "name": it["name"],
            "is_kr": is_kr,
            "buy_price": it["buy_price"],
            "cur_price": it["cur_price"],
            "ret_pct": it["local_ret_pct"],
            "eval_weight": cur_weight_auto,
            "hist": info.get("hist"),
        }
    )

sp_hist = bundle.get("sp_hist")
sp_ret_1y = 0.0
if sp_hist is not None and not sp_hist.empty and "Close" in sp_hist.columns:
    sp_close = sp_hist["Close"].dropna()
    if len(sp_close) >= 2:
        sp_ret_1y = (float(sp_close.iloc[-1]) / float(sp_close.iloc[0]) - 1.0) * 100.0

invested_principal_total = total_buy_amount_krw + total_cash_krw
total_portfolio_ret_pct = (
    ((total_asset_eval - invested_principal_total) / invested_principal_total * 100.0)
    if invested_principal_total > 0
    else 0.0
)

stock_weight_pct = (total_eval_amount_krw / denom_balance * 100.0)
cash_weight_pct = (total_cash_krw / denom_balance * 100.0)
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

act0, act1, act2, act3, act4 = st.columns([1.4, 1.8, 1, 1, 1])
with act0:
    if st.button("💾 08:00 자동갱신 목록 저장", use_container_width=True):
        save_portfolio_config(
            {
                "current_total_balance": current_total_balance,
                "apply_fx_diff": apply_fx_diff,
                "buy_fx": buy_fx_input,
                "cash_krw": cash_krw,
                "cash_usd": cash_usd,
                "holdings": active_df[["종목코드", "매입가", "보유수량"]].to_dict(orient="records"),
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
        f"- 기준 현재 총잔고: {denom_balance:,.0f}원\n"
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

st.markdown(
    f"""
    <div class="ppt-slide">
        <div class="ppt-header">
            <span class="ppt-brand">미래에셋증권 일산WM</span>
            <h2 class="ppt-title">WRAP 포트폴리오 현황 · 표 1 (수량 기반 자동 비중 산출)</h2>
            <span class="ppt-no">REPORT 01 / 04</span>
        </div>
        <div class="ppt-slide-sub">
            기준 총잔고: {denom_balance:,.0f}원 · 현재환율: {cur_fx:,.2f}원/$ {"(매입환율 " + f"{effective_buy_fx:,.2f}원 적용)" if apply_fx_diff else "(순수 주가변동 기준)"}
            · 원화현금: {cash_krw:,.0f}원 · 달러현금: ${cash_usd:,.2f} ({cash_usd_krw:,.0f}원) · 업데이트: {bundle['updated_at']}
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

render_wm_table(df1_out)

ret_color = "#DC2626" if total_portfolio_ret_pct >= 0 else "#2563EB"
bm_color = "#DC2626" if vs_sp500_diff >= 0 else "#2563EB"

st.markdown(
    f"""
    <div class="kpi-grid">
        <div class="kpi-card">
            <div class="kpi-label">총 편입 종목수</div>
            <div class="kpi-val">{active_stock_count}개</div>
            <div class="kpi-sub">관심종목(0주) 제외</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-label">주식 매입총액</div>
            <div class="kpi-val">{total_buy_amount_krw:,.0f}원</div>
            <div class="kpi-sub">수량 × 매입가 합계</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-label">주식비중 / 현금비중</div>
            <div class="kpi-val">{stock_weight_pct:.1f}% / {cash_weight_pct:.1f}%</div>
            <div class="kpi-sub">현재 총잔고 대비</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-label">총 평가금액</div>
            <div class="kpi-val">{total_asset_eval:,.0f}원</div>
            <div class="kpi-sub">주식평가 + 보유현금</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-label">총 수익률</div>
            <div class="kpi-val" style="color:{ret_color} !important;">{total_portfolio_ret_pct:+.2f}%</div>
            <div class="kpi-sub">전체 포트폴리오 기준</div>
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

st.markdown(
    """
    <div class="ppt-slide">
        <div class="ppt-header">
            <span class="ppt-brand">미래에셋증권 일산WM</span>
            <h2 class="ppt-title">표 2 · 미국 주식 수급·옵션 시그널 &amp; 표 3 · 국내 주식 수급·기술적 시그널</h2>
            <span class="ppt-no">REPORT 02 / 04</span>
        </div>
        <div class="ppt-slide-sub">
            미국 주식: 기관 매집강도 + 옵션 PCR·Call/Put Wall + 기술적 분석  |  국내 주식: 외국인·기관 5일 누적 순매수 + Investing.com 기술적 매매시그널
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

st.markdown("#### 🇺🇸 표 2 · 미국 주식 수급·옵션 동향 및 매매시그널")
if not df2_out.empty:
    render_wm_table(df2_out)
else:
    st.info("등록된 미국 주식이 없습니다.")

st.markdown("#### 🇰🇷 표 3 · 국내 주식 외국인·기관 수급 및 기술적 매매시그널")
if not df3_out.empty:
    render_wm_table(df3_out)
else:
    st.info("등록된 국내 주식이 없습니다.")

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

st.markdown(
    """
    <div class="ppt-slide">
        <div class="ppt-header">
            <span class="ppt-brand">미래에셋증권 일산WM</span>
            <h2 class="ppt-title">WRAP 포트폴리오 누적 수익률 vs 벤치마크 (S&amp;P 500)</h2>
            <span class="ppt-no">REPORT 04 / 04</span>
        </div>
        <div class="ppt-slide-sub">
            보유수량 평가비중 가중 기준 WRAP 포트폴리오 1년 누적 수익률(%)과 S&amp;P 500 수익률(%) 추이 비교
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
for item in chart_items:
    w = item["eval_weight"]
    if w <= 0:
        continue
    df = item["hist"]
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
