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
        raw_txt = re.
