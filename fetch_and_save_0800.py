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

US_KR_NAME_MAP = {
    "NVDA": "엔비디아",
    "AVGO": "브로드컴",
    "MU": "마이크론 테크놀로지",
    "SNDK": "샌디스크",
    "WDC": "웨스턴 디지털",
    "STX": "씨게이트",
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
    "ETN": "이튼",
    "LITE": "루멘텀 홀딩스",
    "COHR": "코히어런트",
    "CIEN": "시에나",
    "FN": "패브리넷",
    "CRWV": "코어위브",
    "IREN": "아이렌",
    "APLD": "어플라이드 디지털",
    "NBIS": "네비우스 그룹",
    "WULF": "테라울프",
    "CORZ": "코어 사이언티픽",
    "CIFR": "사이퍼 마이닝",
    "CLSK": "클린스파크",
    "MARA": "마라 홀딩스",
    "RIOT": "라이엇 플랫폼스",
    "SMCI": "슈퍼마이크로 컴퓨터",
    "DELL": "델 테크놀로지스",
    "HPE": "휴렛팩커드 엔터프라이즈",
    "PLTR": "팔란티어 테크놀로지스",
    "SNOW": "스노우플레이크",
    "MDB": "몽고DB",
    "DDOG": "데이터독",
    "NET": "클라우드플레어",
    "PANW": "팔로알토 네트웍스",
    "CRWD": "크라우드스트라이크",
    "ZS": "지스케일러",
    "FTNT": "포티넷",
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
    "ADBE": "어도비",
    "APP": "앱러빈",
    "IOT": "삼사라",
    "IONQ": "아이온큐",
    "RGTI": "리게티 컴퓨팅",
    "QBTS": "디웨이브 퀀텀",
    "SOUN": "사운드하운드 AI",
    "CEG": "컨스텔레이션 에너지",
    "VST": "비스트라 에너지",
    "TLN": "탈렌 에너지",
    "OKLO": "오클로",
    "SMR": "뉴스케일 파워",
    "CCJ": "카메코",
    "LLY": "일라이 릴리",
    "NVO": "노보 노디스크",
    "UNH": "유나이티드헬스",
    "ISRG": "인튜이티브 서지컬",
    "JPM": "JP모건 체이스",
    "GS": "골드만삭스",
    "MS": "모건스탠리",
    "V": "비자",
    "MA": "마스터카드",
    "COIN": "코인베이스",
    "HOOD": "로빈후드",
    "MSTR": "스트래티지",
    "COST": "코스트코",
    "WMT": "월마트",
    "BRK-B": "버크셔 해서웨이 B",
    "SPY": "SPDR S&P500 ETF",
    "QQQ": "인베스코 QQQ ETF",
    "SOXX": "iShares 반도체 ETF",
    "SMH": "반에크 반도체 ETF",
}


def is_korean_code(code: str) -> bool:
    c = code.strip().upper()
    return (c.isdigit() and len(c) == 6) or c.endswith(".KS") or c.endswith(".KQ")


def clean_kr_code(code: str) -> str:
    return code.strip().upper().split(".")[0]


def parse_price_str(v) -> float:
    if v is None:
        return 0.0
    s = re.sub(r"[^0-9.\-]", "", str(v))
    try:
        return float(s) if s not in ("", "-", ".") else 0.0
    except ValueError:
        return 0.0


def fetch_us_korean_name(ticker: str) -> str:
    t = ticker.strip().upper()
    if t in US_KR_NAME_MAP:
        return US_KR_NAME_MAP[t]

    try:
        ac_url = f"https://ac.stock.naver.com/ac?q={t}&target=stock"
        r = requests.get(ac_url, headers=HEADERS, timeout=4)
        if r.status_code == 200:
            items = r.json().get("items", [])
            for it in items:
                it_code = str(it.get("code", "")).upper()
                reuters = str(it.get("reutersCode", "")).upper()
                if it_code == t or reuters.startswith(f"{t}."):
                    if it.get("name"):
                        return str(it["name"]).strip()
    except Exception:
        pass

    for suffix in [".O", ".N", ".K", ".A", ""]:
        try:
            url = f"https://api.stock.naver.com/stock/{t}{suffix}/basic"
            r = requests.get(url, headers=HEADERS, timeout=4)
            if r.status_code == 200:
                data = r.json()
                k_name = data.get("stockName") or data.get("stockNameEng")
                if k_name:
                    return str(k_name).strip()
        except Exception:
            pass

    try:
        info = yf.Ticker(t).info or {}
        return info.get("shortName") or info.get("longName") or t
    except Exception:
        return t


def fetch_realtime_usdkrw() -> tuple[float, pd.DataFrame]:
    cur_fx = 0.0
    try:
        r = requests.get(
            "https://m.stock.naver.com/front-api/marketIndex/productDetail?category=exchange&reutersCode=FX_USDKRW",
            headers=HEADERS,
            timeout=4,
        )
        if r.status_code == 200:
            res_json = r.json().get("result", {})
            cur_fx = parse_price_str(res_json.get("calcPrice") or res_json.get("closePrice"))
    except Exception:
        pass

    fx_hist = pd.DataFrame()
    try:
        fx_tk = yf.Ticker("KRW=X")
        fx_hist = fx_tk.history(period="1y", interval="1d", auto_adjust=False)
        if not fx_hist.empty and "Close" in fx_hist.columns:
            fx_hist = fx_hist[["Close"]].dropna()
            fx_hist.index = fx_hist.index.tz_localize(None)
            if cur_fx <= 500:
                cur_fx = float(fx_hist["Close"].iloc[-1])
    except Exception:
        pass

    if cur_fx <= 500:
        cur_fx = 1415.0
    return cur_fx, fx_hist


def fmt_qty(val: int) -> str:
    if val > 0:
        return f"순매수 (+{val:,}주)"
    elif val < 0:
        return f"순매도 ({val:,}주)"
    return "보합 (0주)"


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


def calc_investing_technical_signal(hist: pd.DataFrame) -> str:
    """Investing.com 기술적 분석 방식: 이동평균선(MA 5/10/20/50/100/200) + 기술지표(RSI/MACD/Stoch/CCI) 종합 판정"""
    if hist is None or len(hist) < 25 or "Close" not in hist.columns:
        return "중립"
    close = hist["Close"].dropna()
    if len(close) < 25:
        return "중립"

    high = hist["High"].dropna() if "High" in hist.columns else close
    low = hist["Low"].dropna() if "Low" in hist.columns else close
    last = float(close.iloc[-1])

    # 1) 이동평균선 시그널 (최대 6개: MA5, MA10, MA20, MA50, MA100, MA200)
    ma_buy, ma_sell = 0, 0
    for p in [5, 10, 20, 50, 100, 200]:
        if len(close) >= p:
            ma_val = float(close.rolling(p).mean().iloc[-1])
            if last > ma_val:
                ma_buy += 1
            elif last < ma_val:
                ma_sell += 1

    # 2) 기술적 보조지표 시그널 (RSI 14, MACD 12-26, Stochastic 14, CCI 20)
    ind_buy, ind_sell = 0, 0

    # RSI(14)
    rsi = calc_rsi(close, 14)
    if rsi > 52 and rsi < 78:
        ind_buy += 1
    elif rsi < 48 or rsi >= 80:
        ind_sell += 1

    # MACD(12, 26, 9)
    ema12 = close.ewm(span=12, adjust=False).mean()
    ema26 = close.ewm(span=26, adjust=False).mean()
    macd_line = ema12 - ema26
    macd_hist = float((macd_line - macd_line.ewm(span=9, adjust=False).mean()).iloc[-1])
    if macd_hist > 0:
        ind_buy += 1
    elif macd_hist < 0:
        ind_sell += 1

    # Stochastic(14, 3)
    if len(low) >= 14 and len(high) >= 14:
        low14 = low.rolling(14).min()
        high14 = high.rolling(14).max()
        denom = (high14 - low14).replace(0, np.nan)
        stoch_k = float((((close - low14) / denom) * 100).rolling(3).mean().iloc[-1])
        if pd.notna(stoch_k):
            if 50 < stoch_k < 82:
                ind_buy += 1
            elif stoch_k < 45 or stoch_k >= 85:
                ind_sell += 1

    # CCI(20)
    if len(close) >= 20:
        tp = (high.reindex(close.index).fillna(close) + low.reindex(close.index).fillna(close) + close) / 3.0
        sma_tp = tp.rolling(20).mean()
        mad = tp.rolling(20).apply(lambda x: np.mean(np.abs(x - np.mean(x))), raw=True).replace(0, np.nan)
        cci = float(((tp - sma_tp) / (0.015 * mad)).iloc[-1])
        if pd.notna(cci):
            if cci > 50:
                ind_buy += 1
            elif cci < -50:
                ind_sell += 1

    total_buy = ma_buy + ind_buy
    total_sell = ma_sell + ind_sell
    net = total_buy - total_sell

    if net >= 5:
        verdict = "적극 매수"
    elif net >= 2:
        verdict = "매수"
    elif net <= -5:
        verdict = "적극 매도"
    elif net <= -2:
        verdict = "매도"
    else:
        verdict = "중립"

    return f"{verdict} (매수{total_buy}·매도{total_sell})"


def fetch_kr_stock_bundle(code6: str) -> dict:
    """국내주식: 네이버 실시간 현재가·종목명·일봉(OHLCV) + 외국인/기관 5일 누적 수급 + Investing.com 기술적 시그널"""
    res = {
        "name": code6,
        "cur_price": 0.0,
        "hist": pd.DataFrame(),
        "foreign": "집계중",
        "institution": "집계중",
        "inv_sig": "중립",
    }

    # 1) 네이버 모바일 기본정보 API (한글 종목명 + 실제 현재가)
    try:
        basic_url = f"https://m.stock.naver.com/api/stock/{code6}/basic"
        r_basic = requests.get(basic_url, headers=HEADERS, timeout=5)
        if r_basic.status_code == 200:
            b_json = r_basic.json()
            if b_json.get("stockName"):
                res["name"] = str(b_json["stockName"]).strip()
            p = parse_price_str(b_json.get("closePrice"))
            if p > 0:
                res["cur_price"] = p
    except Exception:
        pass

    # 2) 네이버 fchart API로 1년 일봉(시가·고가·저가·종가·거래량) 조회 -> 기술적 시그널 산출용
    try:
        chart_url = (
            f"https://fchart.stock.naver.com/siseJson.nhn?symbol={code6}&requestType=1"
            f"&startTime={(datetime.now() - timedelta(days=380)).strftime('%Y%m%d')}"
            f"&endTime={datetime.now().strftime('%Y%m%d')}&timeframe=day"
        )
        r_chart = requests.get(chart_url, headers=HEADERS, timeout=6)
        if r_chart.status_code == 200:
            rows = re.findall(r'\["(\d{8})",\s*(\d+),\s*(\d+),\s*(\d+),\s*(\d+),\s*(\d+)', r_chart.text)
            if rows:
                dates = [pd.to_datetime(x[0], format="%Y%m%d") for x in rows]
                df_kr = pd.DataFrame(
                    {
                        "Open": [float(x[1]) for x in rows],
                        "High": [float(x[2]) for x in rows],
                        "Low": [float(x[3]) for x in rows],
                        "Close": [float(x[4]) for x in rows],
                        "Volume": [float(x[5]) for x in rows],
                    },
                    index=dates,
                )
                df_kr.index.name = "Date"
                res["hist"] = df_kr
                if res["cur_price"] <= 0:
                    res["cur_price"] = float(df_kr["Close"].iloc[-1])
                res["inv_sig"] = calc_investing_technical_signal(df_kr)
    except Exception:
        pass

    # 3) 최근 5거래일 외국인·기관 누적 순매수
    try:
        trend_url = f"https://m.stock.naver.com/api/stock/{code6}/trend"
        r_trend = requests.get(trend_url, headers=HEADERS, timeout=5)
        if r_trend.status_code == 200:
            t_list = r_trend.json()
            if isinstance(t_list, list) and len(t_list) > 0:
                recent5 = t_list[:5]

                def p_int(v) -> int:
                    if v is None:
                        return 0
                    s = re.sub(r"[^0-9\-]", "", str(v))
                    return int(s) if s not in ("", "-") else 0

                frgn_5d = sum(p_int(x.get("foreignerPureBuyQuant")) for x in recent5)
                inst_5d = sum(p_int(x.get("organPureBuyQuant")) for x in recent5)
                res["foreign"] = f"5일 {fmt_qty(frgn_5d)}"
                res["institution"] = f"5일 {fmt_qty(inst_5d)}"
    except Exception:
        pass

    return res


def download_single_us_df(ticker: str) -> tuple[float, pd.DataFrame]:
    t = ticker.strip().upper()
    try:
        tk = yf.Ticker(t)
        df = tk.history(period="1y", interval="1d", auto_adjust=False)
        if df is not None and not df.empty and "Close" in df.columns:
            cols = [c for c in ["Open", "High", "Low", "Close", "Volume"] if c in df.columns]
            df = df[cols].dropna(subset=["Close"]).copy()
            df.index = df.index.tz_localize(None)
            df.index.name = "Date"
            cur_p = float(df["Close"].iloc[-1])
            return cur_p, df
    except Exception:
        pass
    return 0.0, pd.DataFrame()


def analyze_us_institutional_and_options(yf_ticker: str, hist: pd.DataFrame) -> dict:
    hf_score = 0
    opt_score = 0

    inst_pct = None
    short_pct = None
    tk = yf.Ticker(yf_ticker)
    try:
        info = tk.info or {}
        inst_pct = info.get("heldPercentInstitutions")
        short_pct = info.get("shortPercentOfFloat")
    except Exception:
        pass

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

    inst_txt = f"기관보유 {inst_pct * 100:.1f}%" if isinstance(inst_pct, (int, float)) else "기관수급 추적"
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

            call_wall = float(calls.loc[calls["openInterest"].fillna(0).idxmax(), "strike"]) if (not calls.empty and c_oi > 0) else 0.0
            put_wall = float(puts.loc[puts["openInterest"].fillna(0).idxmax(), "strike"]) if (not puts.empty and p_oi > 0) else 0.0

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

    return {"hf_trend": hf_summary, "opt_trend": opt_summary, "sig_g": sig_g}


def build_bundle(codes: list[str]) -> dict:
    cur_fx, fx_df = fetch_realtime_usdkrw()
    _, sp_df = download_single_us_df("^GSPC")

    stocks = {}
    for raw_code in codes:
        c = raw_code.strip().upper()
        if not c:
            continue
        is_kr = is_korean_code(c)

        if not is_kr:
            cur_price, df = download_single_us_df(c)
            auto_name = fetch_us_korean_name(c)
            us_an = analyze_us_institutional_and_options(c, df)
            inv_sig = calc_investing_technical_signal(df)
            stocks[c] = {
                "yf_ticker": c,
                "auto_name": auto_name,
                "is_kr": False,
                "cur_price": cur_price,
                "hist": df,
                "hf_trend": us_an["hf_trend"],
                "opt_trend": us_an["opt_trend"],
                "g_sig": us_an["sig_g"],
                "inv_sig": inv_sig,
                "kr_flow": {"foreign": "-", "institution": "-"},
            }
        else:
            code6 = clean_kr_code(c)
            kr_res = fetch_kr_stock_bundle(code6)
            stocks[c] = {
                "yf_ticker": f"{code6}.KS",
                "auto_name": kr_res["name"],
                "is_kr": True,
                "cur_price": kr_res["cur_price"],
                "hist": kr_res["hist"],
                "hf_trend": "-",
                "opt_trend": "-",
                "g_sig": "-",
                "inv_sig": kr_res["inv_sig"],
                "kr_flow": {
                    "foreign": kr_res["foreign"],
                    "institution": kr_res["institution"],
                },
            }

    return {
        "schema_ver": 4,
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "cur_fx": cur_fx,
        "fx_hist": fx_df,
        "sp_hist": sp_df,
        "stocks": stocks,
    }


def save_cache(bundle: dict):
    os.makedirs(CACHE_DIR, exist_ok=True)
    payload = {
        "schema_ver": 4,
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
    print("08:00 cache v4 updated for:", target_codes)
