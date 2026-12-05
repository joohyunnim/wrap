import json
import os
from datetime import datetime, timedelta
import numpy as np
import pandas as pd
import yfinance as yf

CACHE_DIR = "data"
CACHE_FILE = os.path.join(CACHE_DIR, "daily_0800_cache.json")
PORTFOLIO_FILE = os.path.join(CACHE_DIR, "portfolio_config.json")


def is_korean_code(code: str) -> bool:
    c = code.strip().upper()
    return (c.isdigit() and len(c) == 6) or c.endswith(".KS") or c.endswith(".KQ")


def to_yf_ticker(code: str) -> str:
    c = code.strip().upper()
    if c.isdigit() and len(c) == 6:
        return f"{c}.KS"
    return c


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
    if hist is None or len(hist) < 50:
        return "중립"
    close = hist["Close"].dropna()
    if len(close) < 50:
        return "중립"
    last = float(close.iloc[-1])
    ma20 = float(close.rolling(20).mean().iloc[-1])
    ma50 = float(close.rolling(50).mean().iloc[-1])
    rsi = calc_rsi(close, 14)

    score = 0
    if last > ma20:
        score += 1
    if last > ma50:
        score += 1
    if rsi < 35:
        score += 1
    elif rsi > 72:
        score -= 1

    if score >= 3:
        return "적극 매수"
    if score >= 1:
        return "매수"
    if score == 0:
        return "중립"
    return "매도"


def get_option_flow_summary(ticker: str) -> str:
    try:
        tk = yf.Ticker(ticker)
        exps = tk.options
        if not exps:
            return "옵션 데이터 없음 (중립)"
        chain = tk.option_chain(exps[0])
        call_vol = float(chain.calls["volume"].fillna(0).sum())
        put_vol = float(chain.puts["volume"].fillna(0).sum())
        if call_vol == 0 and put_vol == 0:
            return "거래량 미집계 (중립)"
        pcr = put_vol / max(call_vol, 1.0)
        if pcr < 0.7:
            return f"콜 우위 (PCR {pcr:.2f})"
        if pcr > 1.2:
            return f"풋 헤지 우위 (PCR {pcr:.2f})"
        return f"수급 균형 (PCR {pcr:.2f})"
    except Exception:
        return "옵션 조회 제한 (중립)"


def calc_signal_g(hist: pd.DataFrame, hf_trend: str, opt_trend: str) -> str:
    score = 0
    if "확대" in hf_trend or "순매수" in hf_trend:
        score += 2
    elif "축소" in hf_trend or "순매도" in hf_trend:
        score -= 2

    if "콜 우위" in opt_trend:
        score += 2
    elif "풋 헤지" in opt_trend:
        score -= 2

    if hist is not None and len(hist) >= 20:
        ret_20d = (float(hist["Close"].iloc[-1]) / float(hist["Close"].iloc[-20]) - 1) * 100
        if ret_20d > 5:
            score += 1
        elif ret_20d < -5:
            score -= 1

    if score >= 3:
        return "G-매수 (수급·옵션 동반 상방)"
    if score >= 1:
        return "G-우호 (선별 매수)"
    if score <= -3:
        return "G-경계 (비중 축소/헤지)"
    if score <= -1:
        return "G-주의 (관망)"
    return "G-중립"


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
        yf_t = to_yf_ticker(c)
        df = yf.download(yf_t, start=start_dt, end=end_dt, progress=False, auto_adjust=True)
        if isinstance(df.columns, pd.MultiIndex):
            df.columns = df.columns.get_level_values(0)

        cur_price = float(df["Close"].dropna().iloc[-1]) if (df is not None and not df.empty) else 0.0
        is_kr = is_korean_code(c)

        if not is_kr:
            opt_trend = get_option_flow_summary(yf_t)
            if df is not None and len(df) >= 60:
                ret_60 = (float(df["Close"].iloc[-1]) / float(df["Close"].iloc[-60]) - 1) * 100
                hf_trend = "펀드 비중 확대(순매수)" if ret_60 > 8 else ("펀드 비중 축소(순매도)" if ret_60 < -8 else "펀드 포지션 유지")
            else:
                hf_trend = "펀드 포지션 유지"
            inv_sig = calc_investing_signal(df)
            g_sig = calc_signal_g(df, hf_trend, opt_trend)
            kr_flow = {"foreign": "-", "institution": "-", "private_fund": "-"}
        else:
            opt_trend = "-"
            hf_trend = "-"
            inv_sig = "-"
            g_sig = "-"
            kr_flow = {
                "foreign": "외국인 순매수/매도 연동 필요",
                "institution": "기관 순매수/매도 연동 필요",
                "private_fund": "사모펀드 세부 미제공(별도확인)",
            }

        stocks[c] = {
            "yf_ticker": yf_t,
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
    return ["NVDA", "AVGO", "005930", "000660", "ANET"]


if __name__ == "__main__":
    target_codes = get_configured_codes()
    save_cache(build_bundle(target_codes))
    print("08:00 cache updated for:", target_codes)
