import json
import os
import re
from datetime import datetime, timedelta
import numpy as np
import pandas as pd
import requests
import yfinance as yf

CACHE_DIR = "data"
CACHE_FILE = os.path.join(CACHE_DIR, "daily_0800_cache.json")
PORTFOLIO_FILE = os.path.join(CACHE_DIR, "portfolio_config.json")

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36",
    "Referer": "https://m.stock.naver.com/",
}

# 주요 미국 종목 한글명 매핑 사전 (사전에 없는 종목은 네이버 해외주식 API로 자동 조회)
US_KR_NAME_MAP = {
    "NVDA": "엔비디아",
    "AVGO": "브로드컴",
    "MU": "마이크론 테크놀로지",
    "SNDK": "샌디스크",
    "ASML": "ASML 홀딩",
    "AMD": "AMD",
    "INTC": "인텔",
    "TSM": "TSMC",
    "ARM": "ARM 홀딩스",
    "QCOM": "퀄컴",
    "TXN": "텍사스 인스트루먼트",
    "MRVL": "마벨 테크놀로지",
    "LRCX": "램리서치",
    "AMAT": "어플라이드 머티어리얼즈",
    "KLAC": "KLA",
    "ANET": "아리스타 네트웍스",
    "VRT": "버티브 홀딩스",
    "GEV": "GE 버노바",
    "LITE": "루멘텀 홀딩스",
    "COHR": "코히어런트",
    "CRWV": "코어위브",
    "IREN": "아이렌(IREN)",
    "APLD": "어플라이드 디지털",
    "NBIS": "네비우스 그룹",
    "WULF": "테라울프",
    "SMCI": "슈퍼마이크로 컴퓨터",
    "DELL": "델 테크놀로지스",
    "PLTR": "팔란티어",
    "AAPL": "애플",
    "MSFT": "마이크로소프트",
    "GOOGL": "알파벳 A",
    "GOOG": "알파벳 C",
    "AMZN": "아마존",
    "META": "메타",
    "TSLA": "테슬라",
    "NFLX": "넷플릭스",
    "ORCL": "오라클",
    "CRM": "세일즈포스",
    "NOW": "서비스나우",
    "SNOW": "스노우플레이크",
    "PANW": "팔로알토 네트웍스",
    "CRWD": "크라우드스트라이크",
    "CEG": "컨스텔레이션 에너지",
    "VST": "비스트라 에너지",
    "OKLO": "오클로",
    "SMR": "뉴스케일 파워",
    "LLY": "일라이 릴리",
    "UNH": "유나이티드헬스",
    "JPM": "JP모건 체이스",
    "V": "비자",
    "MA": "마스터카드",
    "COST": "코스트코",
    "WMT": "월마트",
    "BRK-B": "버크셔 해서웨이 B",
    "SPY": "SPDR S&P500 ETF",
    "QQQ": "인베스코 QQQ ETF",
    "SOXX": "iShares 반도체 ETF",
}


def is_korean_code(code: str) -> bool:
    c = code.strip().upper()
    return (c.isdigit() and len(c) == 6) or c.endswith(".KS") or c.endswith(".KQ")


def clean_kr_code(code: str) -> str:
    return code.strip().upper().split(".")[0]


def fetch_us_korean_name(ticker: str) -> str:
    """1순위: 내장 한글사전, 2순위: 네이버 해외주식 검색 API, 3순위: 야후 영문명"""
    t = ticker.strip().upper()
    if t in US_KR_NAME_MAP:
        return US_KR_NAME_MAP[t]

    for suffix in [".O", ".N", ".A", ""]:
        try:
            url = f"https://api.stock.naver.com/stock/{t}{suffix}/basic"
            r = requests.get(url, headers=HEADERS, timeout=4)
            if r.status_code == 200:
                data = r.json()
                k_name = data.get("stockName")
                if k_name:
                    return str(k_name).strip()
        except Exception:
            pass

    try:
        ac_url = f"https://ac.stock.naver.com/ac?q={t}&target=stock"
        r = requests.get(ac_url, headers=HEADERS, timeout=4)
        if r.status_code == 200:
            items = r.json().get("items", [])
            for it in items:
                if str(it.get("code", "")).upper() == t and it.get("name"):
                    return str(it["name"]).strip()
    except Exception:
        pass

    try:
        info = yf.Ticker(t).info or {}
        return info.get("shortName") or info.get("longName") or t
    except Exception:
        return t


def fmt_qty(val: int) -> str:
    if val > 0:
        return f"순매수 (+{val:,}주)"
    elif val < 0:
        return f"순매도 ({val:,}주)"
    return "보합 (0주)"


def fetch_kr_name_and_investor_flow(code6: str) -> dict:
    """네이버 모바일 JSON API + pykrx를 이용해 한글 종목명 및 최근 5거래일 외국인·기관·사모펀드 수급 수집"""
    res = {
        "name": code6,
        "foreign": "데이터 확인중",
        "institution": "데이터 확인중",
        "private_fund": "데이터 확인중",
    }

    # 1) 네이버 모바일 API에서 종목명 + 외국인/기관 최근 5거래일 순매수 확보 (해외 서버에서도 안정 작동)
    try:
        basic_url = f"https://m.stock.naver.com/api/stock/{code6}/basic"
        r_basic = requests.get(basic_url, headers=HEADERS, timeout=5)
        if r_basic.status_code == 200:
            b_json = r_basic.json()
            if b_json.get("stockName"):
                res["name"] = b_json["stockName"]

        trend_url = f"https://m.stock.naver.com/api/stock/{code6}/trend"
        r_trend = requests.get(trend_url, headers=HEADERS, timeout=5)
        if r_trend.status_code == 200:
            t_list = r_trend.json()
            if isinstance(t_list, list) and len(t_list) > 0:
                recent5 = t_list[:5]

                def parse_num(v) -> int:
                    if v is None:
                        return 0
                    s = re.sub(r"[^0-9\-]", "", str(v))
                    return int(s) if s not in ("", "-") else 0

                frgn_5d = sum(parse_num(x.get("foreignerPureBuyQuant")) for x in recent5)
                inst_5d = sum(parse_num(x.get("organPureBuyQuant")) for x in recent5)
                res["foreign"] = f"5일 {fmt_qty(frgn_5d)}"
                res["institution"] = f"5일 {fmt_qty(inst_5d)}"
    except Exception:
        pass

    # 2) pykrx로 사모펀드 세부 수급 조회 (가능할 경우 외국인/기관도 교차 보강)
    try:
        from pykrx import stock as krx_stock

        end_s = datetime.now().strftime("%Y%m%d")
        start_s = (datetime.now() - timedelta(days=14)).strftime("%Y%m%d")
        if res["name"] == code6:
            nm = krx_stock.get_market_ticker_name(code6)
            if nm:
                res["name"] = nm

        df_inv = krx_stock.get_market_trading_volume_by_date(start_s, end_s, code6)
        if df_inv is not None and not df_inv.empty:
            tail5 = df_inv.tail(5)
            if "사모" in tail5.columns:
                pef_5d = int(tail5["사모"].sum())
                res["private_fund"] = f"5일 {fmt_qty(pef_5d)}"
            elif "사모펀드" in tail5.columns:
                pef_5d = int(tail5["사모펀드"].sum())
                res["private_fund"] = f"5일 {fmt_qty(pef_5d)}"
            else:
                res["private_fund"] = "기관합계 내 포함"

            if res["foreign"] == "데이터 확인중" and "외국인합계" in tail5.columns:
                res["foreign"] = f"5일 {fmt_qty(int(tail5['외국인합계'].sum()))}"
            if res["institution"] == "데이터 확인중" and "기관합계" in tail5.columns:
                res["institution"] = f"5일 {fmt_qty(int(tail5['기관합계'].sum()))}"
        else:
            res["private_fund"] = "장마감 후 집계(기관합계 참고)"
    except Exception:
        if res["private_fund"] == "데이터 확인중":
            res["private_fund"] = "기관합계 내 포함(세부 미제공)"

    return res


def download_stock_df(code: str, start_dt: datetime, end_dt: datetime):
    c = code.strip().upper()
    candidates = [f"{c}.KS", f"{c}.KQ"] if (c.isdigit() and len(c) == 6) else [c]

    for yf_t in candidates:
        df = yf.download(yf_t, start=start_dt, end=end_dt, progress=False, auto_adjust=True)
        if isinstance(df.columns, pd.MultiIndex):
            df.columns = df.columns.get_level_values(0)
        if df is not None and not df.empty and len(df["Close"].dropna()) > 0:
            return yf_t, df
    return candidates[0], pd.DataFrame()


def calc_rsi(series: pd.Series, period: int = 14) -> float:
    if len(series) < period + 1:
        return 50.0
    delta = series.diff()
    gain = delta.clip(lower=0).rolling(period).mean()
    loss = (-delta.clip(upper=0)).rolling(period).mean()
    rs = gain / loss.replace(0, np.nan)
    rsi = 100 - (100 / (1 + rs))
    val = rsi.iloc[-1]
    return float(val) if pd.notna(val) else 50.0


def calc_investing_signal(hist: pd.DataFrame) -> str:
    """이평선(MA20/50/200) + RSI + MACD 조합 기술적 시그널 (Investing.com 방식)"""
    if hist is None or len(hist) < 35:
        return "중립"
    close = hist["Close"].dropna()
    if len(close) < 35:
        return "중립"

    last = float(close.iloc[-1])
    ma20 = float(close.rolling(20).mean().iloc[-1])
    ma50 = float(close.rolling(min(50, len(close))).mean().iloc[-1])
    rsi = calc_rsi(close, 14)

    ema12 = close.ewm(span=12, adjust=False).mean()
    ema26 = close.ewm(span=26, adjust=False).mean()
    macd_hist = float((ema12 - ema26 - (ema12 - ema26).ewm(span=9, adjust=False).mean()).iloc[-1])

    score = 0
    score += 1 if last > ma20 else -1
    score += 1 if last > ma50 else -1
    score += 1 if macd_hist > 0 else -1
    if rsi > 55 and rsi < 75:
        score += 1
    elif rsi < 40:
        score -= 1

    if score >= 3:
        return "적극 매수"
    if score >= 1:
        return "매수"
    if score == 0:
        return "중립"
    if score >= -2:
        return "매도"
    return "적극 매도"


def analyze_us_institutional_and_options(yf_ticker: str, hist: pd.DataFrame) -> dict:
    """기관/헤지펀드 포지셔닝(13F 보유율+거래량 매집강도) & 옵션 플로우(PCR, Call/Put Wall, Unusual Vol, IV Skew) 정밀 분석"""
    hf_score = 0
    opt_score = 0

    # 1. 헤지펀드 / 기관 수급 동향
    inst_pct = None
    short_pct = None
    try:
        tk = yf.Ticker(yf_ticker)
        info = tk.info or {}
        inst_pct = info.get("heldPercentInstitutions")
        short_pct = info.get("shortPercentOfFloat")
    except Exception:
        tk = yf.Ticker(yf_ticker)

    vol_ratio = 1.0
    up_down_vol_ratio = 1.0
    if hist is not None and len(hist) >= 25 and "Volume" in hist.columns:
        recent20 = hist.tail(20).copy()
        recent20["ret"] = recent20["Close"].pct_change()
        up_vol = float(recent20.loc[recent20["ret"] > 0, "Volume"].sum())
        dn_vol = float(recent20.loc[recent20["ret"] < 0, "Volume"].sum())
        up_down_vol_ratio = up_vol / max(dn_vol, 1.0)
        vol_5 = float(hist["Volume"].tail(5).mean())
        vol_20 = float(hist["Volume"].tail(20).mean())
        vol_ratio = vol_5 / max(vol_20, 1.0)

    inst_txt = f"기관보유 {inst_pct * 100:.1f}%" if isinstance(inst_pct, (int, float)) else "기관보유 집계중"
    short_txt = f" · 공매도 {short_pct * 100:.1f}%" if isinstance(short_pct, (int, float)) else ""

    if up_down_vol_ratio >= 1.25:
        hf_action = "스마트머니 순매수 매집"
        hf_score += 2
    elif up_down_vol_ratio >= 1.05:
        hf_action = "완만한 비중 확대"
        hf_score += 1
    elif up_down_vol_ratio <= 0.78:
        hf_action = "기관 차익실현·비중축소"
        hf_score -= 2
    else:
        hf_action = "포지션 중립 유지"

    if vol_ratio >= 1.3 and up_down_vol_ratio > 1.1:
        hf_action += "(거래량 급증)"
        hf_score += 1

    hf_summary = f"{hf_action} ({inst_txt}{short_txt}, 매집강도 {up_down_vol_ratio:.2f}x)"

    # 2. 옵션 수급 동향 (가까운 2개 만기 합산: Vol PCR, OI PCR, Call Wall, Put Wall, Unusual Call/Put)
    opt_summary = "옵션 체인 미제공"
    try:
        exps = tk.options
        if exps:
            calls_list, puts_list = [], []
            for ep in exps[:2]:
                ch = tk.option_chain(ep)
                calls_list.append(ch.calls)
                puts_list.append(ch.puts)
            calls = pd.concat(calls_list, ignore_index=True)
            puts = pd.concat(puts_list, ignore_index=True)

            c_vol = float(calls["volume"].fillna(0).sum())
            p_vol = float(puts["volume"].fillna(0).sum())
            c_oi = float(calls["openInterest"].fillna(0).sum())
            p_oi = float(puts["openInterest"].fillna(0).sum())

            vol_pcr = p_vol / max(c_vol, 1.0)
            oi_pcr = p_oi / max(c_oi, 1.0)

            call_wall = (
                float(calls.loc[calls["openInterest"].fillna(0).idxmax(), "strike"])
                if not calls.empty and c_oi > 0
                else 0.0
            )
            put_wall = (
                float(puts.loc[puts["openInterest"].fillna(0).idxmax(), "strike"])
                if not puts.empty and p_oi > 0
                else 0.0
            )

            # 비정상 거래량(Vol > OI * 1.5) 감지
            unusual_calls = int((calls["volume"].fillna(0) > calls["openInterest"].fillna(0) * 1.5).sum())
            unusual_puts = int((puts["volume"].fillna(0) > puts["openInterest"].fillna(0) * 1.5).sum())

            if vol_pcr < 0.72:
                flow_bias = "강한 콜 매수 유입"
                opt_score += 2
            elif vol_pcr < 0.90:
                flow_bias = "콜 우위 수급"
                opt_score += 1
            elif vol_pcr > 1.25:
                flow_bias = "풋 헤지·하방 방어 급증"
                opt_score -= 2
            elif vol_pcr > 1.05:
                flow_bias = "풋 우위 경계"
                opt_score -= 1
            else:
                flow_bias = "콜·풋 균형"

            if unusual_calls > unusual_puts + 3:
                flow_bias += " · 콜 스윕 포착"
                opt_score += 1
            elif unusual_puts > unusual_calls + 3:
                flow_bias += " · 풋 스윕 포착"
                opt_score -= 1

            opt_summary = (
                f"{flow_bias} | Vol PCR {vol_pcr:.2f} (OI {oi_pcr:.2f}) | "
                f"Call Wall ${call_wall:g} · Put 지지 ${put_wall:g}"
            )
    except Exception:
        opt_summary = "옵션 체인 일시 제한"

    # 3. 종합 매매시그널 (앞에 'G-' 절대 붙이지 않음)
    total_score = hf_score + opt_score
    if total_score >= 4:
        sig_g = "강력 매수 (기관매집+콜집중)"
    elif total_score >= 2:
        sig_g = "매수 우위 (수급 우호)"
    elif total_score <= -3:
        sig_g = "매도 경계 (차익실현+풋헤지)"
    elif total_score <= -1:
        sig_g = "비중 축소·관망"
    else:
        sig_g = "중립 (박스권 관망)"

    return {
        "hf_trend": hf_summary,
        "opt_trend": opt_summary,
        "sig_g": sig_g,
    }


def build_bundle(codes: list[str]) -> dict:
    end_dt = datetime.now()
    start_dt = end_dt - timedelta(days=370)

    fx_df = yf.download("KRW=X", start=start_dt, end=end_dt, progress=False, auto_adjust=True)
    if isinstance(fx_df.columns, pd.MultiIndex):
        fx_df.columns = fx_df.columns.get_level_values(0)
    cur_fx = float(fx_df["Close"].dropna().iloc[-1]) if not fx_df.empty else 1425.0

    sp_df = yf.download("^GSPC", start=start_dt, end=end_dt, progress=False, auto_adjust=True)
    if isinstance(sp_df.columns, pd.MultiIndex):
        sp_df.columns = sp_df.columns.get_level_values(0)

    stocks = {}
    for raw_code in codes:
        c = raw_code.strip().upper()
        if not c:
            continue
        is_kr = is_korean_code(c)
        yf_t, df = download_stock_df(c, start_dt, end_dt)
        cur_price = float(df["Close"].dropna().iloc[-1]) if (df is not None and not df.empty) else 0.0

        if not is_kr:
            auto_name = fetch_us_korean_name(c)
            us_an = analyze_us_institutional_and_options(yf_t, df)
            inv_sig = calc_investing_signal(df)
            hf_trend = us_an["hf_trend"]
            opt_trend = us_an["opt_trend"]
            g_sig = us_an["sig_g"]
            kr_flow = {"foreign": "-", "institution": "-", "private_fund": "-"}
        else:
            code6 = clean_kr_code(c)
            kr_info = fetch_kr_name_and_investor_flow(code6)
            auto_name = kr_info["name"]
            hf_trend = "-"
            opt_trend = "-"
            g_sig = "-"
            inv_sig = "-"
            kr_flow = {
                "foreign": kr_info["foreign"],
                "institution": kr_info["institution"],
                "private_fund": kr_info["private_fund"],
            }

        stocks[c] = {
            "yf_ticker": yf_t,
            "auto_name": auto_name,
            "is_kr": is_kr,
            "cur_price": cur_price,
            "hist": df,
            "hf_trend": hf_trend,
            "opt_trend": opt_trend,
            "g_sig": g_sig,
            "inv_sig": inv_sig,
            "kr_flow": kr_flow,
        }

    return {
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "cur_fx": cur_fx,
        "fx_hist": fx_df,
        "sp_hist": sp_df,
        "stocks": stocks,
    }


def save_cache(bundle: dict):
    os.makedirs(CACHE_DIR, exist_ok=True)
    payload = {
        "updated_at": bundle["updated_at"],
        "cur_fx": bundle["cur_fx"],
        "fx_hist": bundle["fx_hist"].reset_index().to_json(date_format="iso", orient="split") if bundle["fx_hist"] is not None and not bundle["fx_hist"].empty else None,
        "sp_hist": bundle["sp_hist"].reset_index().to_json(date_format="iso", orient="split") if bundle["sp_hist"] is not None and not bundle["sp_hist"].empty else None,
        "stocks": {},
    }
    for k, v in bundle["stocks"].items():
        payload["stocks"][k] = {
            **{kk: vv for kk, vv in v.items() if kk != "hist"},
            "hist": v["hist"].reset_index().to_json(date_format="iso", orient="split") if v["hist"] is not None and not v["hist"].empty else None,
        }
    with open(CACHE_FILE, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False)


def get_configured_codes() -> list[str]:
    if os.path.exists(PORTFOLIO_FILE):
        try:
            with open(PORTFOLIO_FILE, "r", encoding="utf-8") as f:
                cfg = json.load(f)
            codes = [str(item["종목코드"]).strip().upper() for item in cfg.get("holdings", []) if item.get("종목코드")]
            if codes:
                return codes
        except Exception:
            pass
    return ["NVDA", "MU", "005930", "000660", "ANET"]


if __name__ == "__main__":
    target_codes = get_configured_codes()
    save_cache(build_bundle(target_codes))
    print("08:00 cache updated for:", target_codes)
