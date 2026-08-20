import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
import numpy as np
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import yfinance as yf
from datetime import datetime, timedelta, timezone
from concurrent.futures import ThreadPoolExecutor, as_completed
import io
import html
import csv
import json
import re
import time
from typing import Any
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen
import xml.etree.ElementTree as ET

from docx import Document

st.set_page_config(page_title="全球市場總經、PMI、恐慌指數與融資／期現貨儀表板", layout="wide")

IMF_DATAMAPPER_APIS = (
    "https://www.imf.org/external/datamapper/api/v2",
    "https://www.imf.org/external/datamapper/api/v1",
)
MACROMICRO_API = "https://api.macromicro.me/v1"
MACROMICRO_CHINA_URL = "https://www.macromicro.me/macro/cn"
FRED_CSV_URL = "https://fred.stlouisfed.org/graph/fredgraph.csv?id={series_id}"
TREASURY_CURVE_URL = (
    "https://home.treasury.gov/resource-center/data-chart-center/interest-rates/pages/xml"
    "?data=daily_treasury_yield_curve&field_tdr_date_value={year}"
)
TREASURY_DEBT_URL = (
    "https://api.fiscaldata.treasury.gov/services/api/fiscal_service/v2/"
    "accounting/od/debt_to_penny?sort=-record_date&page[size]=1"
)

MARKET_IMF_CODES = {
    "台灣 (TAIEX)": "TWN",
    "日本 (Nikkei 225)": "JPN",
    "韓國 (KOSPI)": "KOR",
    "中國 (SSE / 上證指數)": "CHN",
    "香港 (Hang Seng)": "HKG",
    "印度 (India / INDA)": "IND",
    "印尼 (Indonesia / IDX)": "IDN",
    "巴西 (Brazil / EWZ)": "BRA",
    "澳洲 (ASX 200)": "AUS",
    "英國 (FTSE 100)": "GBR",
    "法國 (CAC 40)": "FRA",
    "德國 (DAX Index)": "DEU",
    "美國 (S&P 500)": "USA",
}
INVESTING_COUNTRY_CODES = {
    "台灣 (TAIEX)": 56,
    "日本 (Nikkei 225)": 35,
    "韓國 (KOSPI)": 11,
    "中國 (SSE / 上證指數)": 37,
    "香港 (Hang Seng)": 39,
    "印度 (India / INDA)": 14,
    "印尼 (Indonesia / IDX)": 48,
    "巴西 (Brazil / EWZ)": 32,
    "澳洲 (ASX 200)": 25,
    "英國 (FTSE 100)": 4,
    "法國 (CAC 40)": 22,
    "德國 (DAX Index)": 17,
    "美國 (S&P 500)": 5,
}
MARKET_FUNDAMENTAL_TICKERS = {
    "台灣 (TAIEX)": "EWT",
    "日本 (Nikkei 225)": "EWJ",
    "韓國 (KOSPI)": "EWY",
    "中國 (SSE / 上證指數)": "MCHI",
    "香港 (Hang Seng)": "EWH",
    "印度 (India / INDA)": "INDA",
    "印尼 (Indonesia / IDX)": "EIDO",
    "巴西 (Brazil / EWZ)": "EWZ",
    "澳洲 (ASX 200)": "EWA",
    "英國 (FTSE 100)": "EWU",
    "法國 (CAC 40)": "EWQ",
    "德國 (DAX Index)": "EWG",
    "美國 (S&P 500)": "SPY",
}
BOND_FLOW_PROXY_ETFS = {
    "UST": ("SHY", "IEF", "TLT"),
    "HY": ("HYG", "JNK"),
    "EM": ("EMB", "VWOB"),
}
HTTP_HEADERS = {
    "Accept": "application/json, text/plain, */*",
    "User-Agent": "ChinaMacroDashboard/2.0 (+Streamlit; data verification)",
}


def _get_secret(name: str, default: Any = None) -> Any:
    """Safely read an optional Streamlit secret without breaking local runs."""
    try:
        return st.secrets.get(name, default)
    except Exception:
        return default


def _request_json(url: str, headers: dict | None = None, timeout: int = 12) -> dict:
    """GET JSON with bounded retries; raises a useful final error."""
    merged_headers = {**HTTP_HEADERS, **(headers or {})}
    last_error = None
    for attempt in range(2):
        try:
            request = Request(url, headers=merged_headers, method="GET")
            with urlopen(request, timeout=timeout) as response:
                return json.loads(response.read().decode("utf-8"))
        except (HTTPError, URLError, TimeoutError, ValueError) as exc:
            last_error = exc
            if attempt < 1:
                time.sleep(0.5 * (2 ** attempt))
    raise RuntimeError(f"資料請求失敗：{url} ({last_error})")


def _request_text(url: str, headers: dict | None = None, timeout: int = 12) -> str:
    merged_headers = {**HTTP_HEADERS, **(headers or {})}
    last_error = None
    for attempt in range(2):
        try:
            request = Request(url, headers=merged_headers, method="GET")
            with urlopen(request, timeout=timeout) as response:
                return response.read().decode("utf-8", errors="replace")
        except (HTTPError, URLError, TimeoutError, ValueError) as exc:
            last_error = exc
            if attempt < 1:
                time.sleep(0.5 * (2 ** attempt))
    raise RuntimeError(f"資料請求失敗：{url} ({last_error})")


def _valid_number(value: Any, lower: float, upper: float) -> float | None:
    """Convert to float and reject impossible/out-of-range observations."""
    try:
        number = float(str(value).replace(",", "").replace("%", "").strip())
    except (TypeError, ValueError):
        return None
    if not np.isfinite(number) or not lower <= number <= upper:
        return None
    return number


def _extract_series_pairs(payload: Any) -> list[tuple[str, float]]:
    """Accept MacroMicro's documented {series:[{date,val}]} and common JSON shapes."""
    pairs: list[tuple[str, float]] = []

    def walk(node: Any) -> None:
        if isinstance(node, list):
            for item in node:
                walk(item)
            return
        if not isinstance(node, dict):
            return

        date_value = next((node.get(k) for k in ("date", "period", "time", "TIME_PERIOD") if node.get(k) is not None), None)
        number_value = next((node.get(k) for k in ("val", "value", "obs_value", "OBS_VALUE") if node.get(k) is not None), None)
        if date_value is not None and number_value is not None:
            parsed = _valid_number(number_value, -1e15, 1e15)
            if parsed is not None:
                pairs.append((str(date_value), parsed))

        for key, value in node.items():
            if re.fullmatch(r"(?:19|20)\d{2}(?:[-/]\d{1,2}(?:[-/]\d{1,2})?|\s*Q[1-4])?", str(key)):
                parsed = _valid_number(value, -1e15, 1e15)
                if parsed is not None:
                    pairs.append((str(key), parsed))
            elif isinstance(value, (dict, list)):
                walk(value)

    walk(payload)
    deduped = {(period, value) for period, value in pairs}
    return sorted(deduped, key=lambda item: item[0])


def _latest_pair(pairs: list[tuple[str, float]]) -> tuple[str, float] | None:
    def period_key(item: tuple[str, float]) -> tuple[int, int, int, str]:
        period = item[0].strip()
        match = re.match(r"((?:19|20)\d{2})\s*Q([1-4])", period, flags=re.IGNORECASE)
        if match:
            return int(match.group(1)), int(match.group(2)) * 3, 1, period
        match = re.match(r"((?:19|20)\d{2})[-/](\d{1,2})(?:[-/](\d{1,2}))?", period)
        if match:
            return int(match.group(1)), int(match.group(2)), int(match.group(3) or 1), period
        match = re.match(r"((?:19|20)\d{2})", period)
        return (int(match.group(1)), 1, 1, period) if match else (0, 0, 0, period)

    return max(pairs, key=period_key) if pairs else None


def _imf_country_map(payload: dict, indicator: str) -> dict:
    """Accept both DataMapper v2 and legacy v1 response envelopes."""
    candidates: list[Any] = []
    values = payload.get("values", {}) if isinstance(payload, dict) else {}
    if isinstance(values, dict):
        candidates.extend((values.get(indicator), values))
    if isinstance(payload, dict):
        candidates.append(payload.get(indicator))

    def walk(node: Any) -> dict | None:
        if not isinstance(node, dict):
            return None
        if any(re.fullmatch(r"[A-Z]{3}", str(key)) and isinstance(value, dict) for key, value in node.items()):
            return node
        for key, value in node.items():
            if key == indicator or key in {"data", "series", "values"}:
                found = walk(value)
                if found is not None:
                    return found
        return None

    for candidate in candidates:
        found = walk(candidate)
        if found is not None:
            return found
    found = walk(payload)
    if found is None:
        raise RuntimeError(f"IMF 回傳格式中找不到 {indicator} 的國家序列")
    return found


def _clean_annual_series(raw_series: Any) -> dict[str, float]:
    if not isinstance(raw_series, dict):
        return {}
    output = {}
    for year, value in raw_series.items():
        if not re.fullmatch(r"(?:19|20)\d{2}", str(year)):
            continue
        checked = _valid_number(value, -1e15, 1e15)
        if checked is not None:
            output[str(year)] = checked
    return output


def _request_imf_country_map(indicator: str, countries: str = "") -> tuple[dict, str]:
    errors = []
    suffix = f"/{countries}" if countries else ""
    for base_url in IMF_DATAMAPPER_APIS:
        url = f"{base_url}/{indicator}{suffix}"
        try:
            payload = _request_json(url)
            country_map = _imf_country_map(payload, indicator)
            if country_map:
                return country_map, url
            errors.append(f"{url}: 空資料")
        except Exception as exc:
            errors.append(f"{url}: {exc}")
    raise RuntimeError("；".join(errors))


@st.cache_data(ttl=21600, show_spinner=False)
def fetch_imf_datamapper(indicator: str, country: str = "CHN") -> dict:
    """Fetch the current-year IMF DataMapper value plus the complete annual series."""
    country_map, url = _request_imf_country_map(indicator, country)
    series = _clean_annual_series(country_map.get(country))
    if not series:
        raise RuntimeError(f"IMF {indicator}/{country} 沒有可用數值")

    current_year = str(datetime.now(timezone.utc).year)
    selected_year = current_year if current_year in series else max(
        (year for year in series if year <= current_year),
        default=max(series),
    )
    return {
        "value": series[selected_year],
        "period": selected_year,
        "series": series,
        "source": f"{url}",
        "source_name": "IMF DataMapper / WEO",
        "kind": "年度預測/估計",
    }


@st.cache_data(ttl=21600, show_spinner=False)
def fetch_macromicro_series(stat_id: str, _api_key: str) -> dict:
    """Fetch one licensed MacroMicro series using its official API."""
    url = f"{MACROMICRO_API}/stats/series/{stat_id}"
    payload = _request_json(url, headers={"Authorization": f"Bearer {_api_key}"})
    pairs = _extract_series_pairs(payload)
    latest = _latest_pair(pairs)
    if latest is None:
        raise RuntimeError(f"MacroMicro stat_id={stat_id} 沒有可解析的序列")
    period, value = latest
    return {
        "value": value,
        "period": period,
        "source": f"https://www.macromicro.me/macro/cn",
        "source_name": "MacroMicro 官方 API",
        "kind": "最新實際值",
        "stat_id": str(stat_id),
        "series": {period: value for period, value in pairs},
    }


@st.cache_data(ttl=21600, show_spinner=False)
def fetch_china_lpr() -> dict:
    """Read the official ChinaMoney LPR page without bypassing access controls."""
    url = "https://www.chinamoney.com.cn/chinese/bklpr/"
    page = html.unescape(_request_text(url, timeout=15))
    text = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", page))
    patterns = [
        r"(20\d{2}[-/.年]\d{1,2}[-/.月]\d{1,2}日?).{0,240}?1年期.{0,80}?(\d+(?:\.\d+)?)\s*%.{0,180}?5年期以上.{0,80}?(\d+(?:\.\d+)?)\s*%",
        r"(20\d{2}[-/.年]\d{1,2}[-/.月]\d{1,2}日?).{0,240}?(\d+(?:\.\d+)?)\s*%.{0,180}?(\d+(?:\.\d+)?)\s*%",
    ]
    match = next((re.search(pattern, text, flags=re.IGNORECASE) for pattern in patterns if re.search(pattern, text, flags=re.IGNORECASE)), None)
    if not match:
        raise RuntimeError("中國貨幣網頁面未找到可解析的 LPR 數值")
    one_year = _valid_number(match.group(2), 0, 20)
    five_year = _valid_number(match.group(3), 0, 20)
    if one_year is None or five_year is None:
        raise RuntimeError("中國 LPR 超出合理範圍")
    return {
        "period": match.group(1),
        "value": one_year,
        "one_year": one_year,
        "five_year": five_year,
        "source": url,
        "source_name": "中國貨幣網／全國銀行間同業拆借中心",
        "kind": "官方每月報價",
    }


@st.cache_data(ttl=21600, show_spinner=False)
def fetch_macromicro_public_china() -> dict:
    """Read only publicly exposed China summary cards; never bypass login or 403."""
    request = Request(MACROMICRO_CHINA_URL, headers=HTTP_HEADERS, method="GET")
    with urlopen(request, timeout=20) as response:
        page_html = response.read().decode("utf-8", errors="replace")
    text = html.unescape(re.sub(r"<[^>]+>", " ", page_html))
    text = re.sub(r"\s+", " ", text)

    patterns = {
        "gdp_yoy": r"中國\s*-?\s*實質國內生產總值.*?(20\d{2}\s*Q[1-4]).{0,100}?(-?\d+(?:\.\d+)?)\s*%",
        "cpi_yoy": r"中國\s*-?\s*(?:消費者物價|CPI).*?(20\d{2}[-/]?\d{1,2}).{0,100}?(-?\d+(?:\.\d+)?)\s*%",
        "mfg_pmi": r"中國\s*-?\s*(?:官方)?製造業\s*PMI.*?(20\d{2}[-/]?\d{1,2}).{0,100}?(\d+(?:\.\d+)?)",
        "svc_pmi": r"中國\s*-?\s*(?:非製造業|服務業).*?PMI.*?(20\d{2}[-/]?\d{1,2}).{0,100}?(\d+(?:\.\d+)?)",
    }
    result = {}
    for key, pattern in patterns.items():
        match = re.search(pattern, text, flags=re.IGNORECASE)
        if match:
            result[key] = {
                "period": match.group(1),
                "value": float(match.group(2)),
                "source": MACROMICRO_CHINA_URL,
                "source_name": "MacroMicro 公開中國頁",
                "kind": "最新實際值",
            }
    if not result:
        raise RuntimeError("MacroMicro 公開頁未提供可機器解析的摘要；請設定官方 API Key")
    return result


def _macromicro_config() -> tuple[str | None, dict[str, str]]:
    """Support both a [macromicro] section and top-level Streamlit secrets."""
    section = _get_secret("macromicro", {}) or {}
    try:
        section = dict(section)
    except Exception:
        section = {}
    api_key = section.get("api_key") or _get_secret("MACROMICRO_API_KEY")
    mapping = {
        "gdp_yoy": section.get("china_gdp_yoy_stat_id") or _get_secret("MACROMICRO_CHINA_GDP_YOY_STAT_ID"),
        "cpi_yoy": section.get("china_cpi_yoy_stat_id") or _get_secret("MACROMICRO_CHINA_CPI_YOY_STAT_ID"),
        "mfg_pmi": section.get("china_mfg_pmi_stat_id") or _get_secret("MACROMICRO_CHINA_MFG_PMI_STAT_ID"),
        "svc_pmi": section.get("china_svc_pmi_stat_id") or _get_secret("MACROMICRO_CHINA_SVC_PMI_STAT_ID"),
        "ppi": section.get("china_ppi_stat_id") or _get_secret("MACROMICRO_CHINA_PPI_STAT_ID"),
        "core_cpi": section.get("china_core_cpi_stat_id") or _get_secret("MACROMICRO_CHINA_CORE_CPI_STAT_ID"),
    }
    extra_series = section.get("series_ids", {}) or {}
    try:
        mapping.update(dict(extra_series))
    except Exception:
        pass
    return api_key, {key: str(value) for key, value in mapping.items() if value not in (None, "")}


def load_china_dynamic_data() -> dict:
    """Load, validate and label all remote observations without hiding failures."""
    points: dict[str, dict] = {}
    errors: list[str] = []
    fetched_at = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")

    api_key, mm_stat_ids = _macromicro_config()
    if api_key and mm_stat_ids:
        for key, stat_id in mm_stat_ids.items():
            if re.match(r"^[A-Z]{3}_", key):
                continue
            try:
                points[key] = fetch_macromicro_series(stat_id, api_key)
            except Exception as exc:
                errors.append(f"MacroMicro {key}: {exc}")

    try:
        points["china_lpr"] = fetch_china_lpr()
    except Exception as exc:
        errors.append(f"中國貨幣網 LPR: {exc}")

    imf_indicators = {"imf_current_account": ("BCA_NGDPD", -100, 100)}
    for key, (indicator, lower, upper) in imf_indicators.items():
        try:
            point = fetch_imf_datamapper(indicator)
            checked = _valid_number(point["value"], lower, upper)
            if checked is None:
                raise ValueError(f"數值 {point['value']} 超出合理範圍 {lower}～{upper}")
            point["value"] = checked
            points[key] = point
        except Exception as exc:
            errors.append(f"IMF {indicator}: {exc}")

    bounds = {
        "gdp_yoy": (-30, 30),
        "cpi_yoy": (-20, 100),
        "mfg_pmi": (0, 100),
        "svc_pmi": (0, 100),
        "ppi": (-100, 500),
        "core_cpi": (-100, 500),
    }
    for key in list(points):
        lower, upper = bounds.get(key, (-100, 500))
        if key in points:
            checked = _valid_number(points[key].get("value"), lower, upper)
            if checked is None:
                errors.append(f"{key}: 數值超出合理範圍，已拒絕套用")
                del points[key]
            else:
                points[key]["value"] = checked

    return {"points": points, "errors": errors, "fetched_at": fetched_at}


@st.cache_data(ttl=21600, show_spinner=False)
def fetch_imf_indicator_all(indicator: str) -> dict[str, dict]:
    """Download one IMF indicator for all countries in one request."""
    countries, url = _request_imf_country_map(indicator)

    current_year = str(datetime.now(timezone.utc).year)
    output = {}
    for country, raw_series in countries.items():
        if not isinstance(raw_series, dict):
            continue
        series = _clean_annual_series(raw_series)
        if not series:
            continue
        selected_year = current_year if current_year in series else max(
            (year for year in series if year <= current_year),
            default=max(series),
        )
        output[country] = {
            "value": series[selected_year],
            "period": selected_year,
            "source": url,
            "source_name": "IMF DataMapper / WEO",
            "kind": "年度預測/估計",
            "series": series,
        }
    return output


def load_global_market_data() -> dict:
    """Load IMF annual data and licensed MacroMicro actual releases for every market."""
    fetched_at = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
    by_market = {name: {"points": {}, "errors": []} for name in MARKET_IMF_CODES}
    indicators = {
        "imf_gdp_growth": ("NGDP_RPCH", -30, 30),
        "imf_cpi": ("PCPIPCH", -20, 100),
        "imf_savings": ("NGSD_NGDP", 0, 100),
        "imf_investment": ("NID_NGDP", 0, 100),
        "imf_export_growth": ("TX_RPCH", -80, 200),
        "imf_import_growth": ("TM_RPCH", -80, 200),
    }
    def load_indicator(item):
        key, (indicator, lower, upper) = item
        return key, indicator, lower, upper, fetch_imf_indicator_all(indicator)

    indicator_results = []
    with ThreadPoolExecutor(max_workers=len(indicators)) as pool:
        futures = {pool.submit(load_indicator, item): item for item in indicators.items()}
        for future in as_completed(futures):
            key, (indicator, lower, upper) = futures[future]
            try:
                indicator_results.append(future.result())
            except Exception as exc:
                for market_name in by_market:
                    by_market[market_name]["errors"].append(f"IMF {indicator}: {exc}")

    for key, indicator, lower, upper, country_data in indicator_results:
        try:
            for market_name, country_code in MARKET_IMF_CODES.items():
                point = country_data.get(country_code)
                if not point:
                    by_market[market_name]["errors"].append(f"IMF {indicator}: 無 {country_code} 資料")
                    continue
                checked = _valid_number(point["value"], lower, upper)
                if checked is None:
                    by_market[market_name]["errors"].append(f"IMF {indicator}: 數值超出合理範圍")
                    continue
                point["value"] = checked
                by_market[market_name]["points"][key] = point
        except Exception as exc:
            for market_name in by_market:
                by_market[market_name]["errors"].append(f"IMF {indicator}: {exc}")

    api_key, mm_stat_ids = _macromicro_config()
    if api_key:
        code_to_market = {code: name for name, code in MARKET_IMF_CODES.items()}
        for config_key, stat_id in mm_stat_ids.items():
            match = re.fullmatch(r"([A-Z]{3})_(gdp_yoy|cpi_yoy|mfg_pmi|svc_pmi|policy_rate|ppi|core_cpi)", config_key)
            if not match or match.group(1) not in code_to_market:
                continue
            country_code, metric = match.groups()
            market_name = code_to_market[country_code]
            try:
                point = fetch_macromicro_series(stat_id, api_key)
                lower, upper = (0, 100) if metric in {"mfg_pmi", "svc_pmi"} else (-30, 100)
                checked = _valid_number(point["value"], lower, upper)
                if checked is None:
                    raise ValueError("數值超出合理範圍")
                point["value"] = checked
                by_market[market_name]["points"][metric] = point
            except Exception as exc:
                by_market[market_name]["errors"].append(f"MacroMicro {metric}: {exc}")

    us_market = "美國 (S&P 500)"
    us_price_loaders = {
        "ppi": lambda: fetch_fred_monthly_yoy("PPIACO", "PPI"),
        "core_cpi": lambda: fetch_fred_monthly_yoy("CPILFESL", "核心 CPI"),
    }
    with ThreadPoolExecutor(max_workers=len(us_price_loaders)) as pool:
        futures = {pool.submit(loader): key for key, loader in us_price_loaders.items()}
        for future in as_completed(futures):
            key = futures[future]
            try:
                by_market[us_market]["points"][key] = future.result()
            except Exception as exc:
                by_market[us_market]["errors"].append(f"FRED {key}: {exc}")

    return {"markets": by_market, "fetched_at": fetched_at}


@st.cache_data(ttl=21600, show_spinner=False)
def fetch_fred_latest(series_id: str) -> dict:
    url = FRED_CSV_URL.format(series_id=series_id)
    rows = list(csv.DictReader(io.StringIO(_request_text(url))))
    observations = []
    for row in rows:
        value = _valid_number(row.get(series_id), -1e9, 1e9)
        date_value = row.get("DATE") or row.get("observation_date")
        if date_value and value is not None:
            observations.append((date_value, value))
    latest = _latest_pair(observations)
    if latest is None:
        raise RuntimeError(f"FRED {series_id} 沒有可用資料")
    return {
        "period": latest[0], "value": latest[1], "source": url,
        "source_name": f"FRED {series_id}", "kind": "最新日資料",
    }


@st.cache_data(ttl=21600, show_spinner=False)
def fetch_fred_monthly_yoy(series_id: str, label: str) -> dict:
    """Calculate a validated year-over-year rate from a monthly FRED index series."""
    url = FRED_CSV_URL.format(series_id=series_id)
    rows = list(csv.DictReader(io.StringIO(_request_text(url))))
    observations = []
    for row in rows:
        value = _valid_number(row.get(series_id), 0.0001, 1e9)
        period = row.get("DATE") or row.get("observation_date")
        if period and value is not None:
            observations.append((period, value))
    observations = sorted(observations, key=lambda item: item[0])
    if len(observations) < 13:
        raise RuntimeError(f"FRED {series_id} 月資料不足 13 期")

    yoy_series = {}
    for index in range(12, len(observations)):
        period, current = observations[index]
        previous = observations[index - 12][1]
        if previous > 0:
            yoy_series[period] = (current / previous - 1) * 100
    if not yoy_series:
        raise RuntimeError(f"FRED {series_id} 無法計算年增率")
    latest_period = max(yoy_series)
    latest_value = _valid_number(yoy_series[latest_period], -100, 500)
    if latest_value is None:
        raise RuntimeError(f"FRED {series_id} 年增率超出合理範圍")
    return {
        "period": latest_period,
        "value": latest_value,
        "series": yoy_series,
        "source": url,
        "source_name": f"FRED／U.S. BLS {series_id}",
        "kind": f"{label} 月度指數計算之年增率",
    }


@st.cache_data(ttl=21600, show_spinner=False)
def fetch_treasury_curve() -> dict:
    year = datetime.now(timezone.utc).year
    url = TREASURY_CURVE_URL.format(year=year)
    root = ET.fromstring(_request_text(url))
    rows = []
    for properties in root.iter():
        if not properties.tag.endswith("properties"):
            continue
        row = {child.tag.split("}")[-1]: child.text for child in properties}
        if row.get("NEW_DATE"):
            rows.append(row)
    if not rows:
        raise RuntimeError("美國財政部殖利率 XML 沒有資料")
    latest = max(rows, key=lambda row: row["NEW_DATE"])
    fields = {
        "1M": "BC_1MONTH", "3M": "BC_3MONTH", "6M": "BC_6MONTH",
        "1Y": "BC_1YEAR", "2Y": "BC_2YEAR", "3Y": "BC_3YEAR",
        "5Y": "BC_5YEAR", "7Y": "BC_7YEAR", "10Y": "BC_10YEAR",
        "20Y": "BC_20YEAR", "30Y": "BC_30YEAR",
    }
    curve = {}
    for maturity, field in fields.items():
        value = _valid_number(latest.get(field), -5, 30)
        if value is not None:
            curve[maturity] = value
    if len(curve) < 6:
        raise RuntimeError("美國財政部殖利率曲線欄位不完整")
    return {
        "period": latest["NEW_DATE"][:10], "curve": curve, "source": url,
        "source_name": "U.S. Treasury Daily Par Yield Curve", "kind": "每日收盤殖利率",
    }


@st.cache_data(ttl=21600, show_spinner=False)
def fetch_us_total_debt() -> dict:
    payload = _request_json(TREASURY_DEBT_URL)
    rows = payload.get("data", [])
    if not rows:
        raise RuntimeError("Debt to the Penny API 沒有資料")
    row = rows[0]
    value = _valid_number(row.get("tot_pub_debt_out_amt"), 1e12, 1e15)
    if value is None:
        raise RuntimeError("美國公債總額格式不正確")
    return {
        "period": row.get("record_date", "—"), "value": value,
        "source": TREASURY_DEBT_URL, "source_name": "U.S. Treasury Fiscal Data",
        "kind": "每日官方資料",
    }


@st.cache_data(ttl=21600, show_spinner=False)
def fetch_bond_etf_flow_proxy(category: str) -> dict:
    """Estimate ETF creations/redemptions from changes in shares outstanding times price."""
    tickers = BOND_FLOW_PROXY_ETFS.get(category, ())
    if not tickers:
        raise RuntimeError(f"未知債券資金流類別：{category}")

    start = datetime.now(timezone.utc) - timedelta(days=120)
    series_by_ticker = {}
    errors = []
    for symbol in tickers:
        try:
            fund = yf.Ticker(symbol)
            shares = fund.get_shares_full(start=start.strftime("%Y-%m-%d"))
            prices = fund.history(period="6mo", auto_adjust=False)
            if shares is None or len(shares) < 2 or prices.empty or "Close" not in prices:
                raise RuntimeError("流通份額或價格歷史不足")

            share_series = pd.to_numeric(shares, errors="coerce").dropna()
            share_series.index = pd.to_datetime(share_series.index, utc=True).tz_localize(None).normalize()
            share_series = share_series.groupby(level=0).last().sort_index()
            close_series = pd.to_numeric(prices["Close"], errors="coerce").dropna()
            close_series.index = pd.to_datetime(close_series.index, utc=True).tz_localize(None).normalize()
            close_series = close_series.groupby(level=0).last().sort_index()

            aligned_shares = share_series.reindex(close_series.index, method="ffill")
            estimated_flow = aligned_shares.diff() * close_series
            estimated_flow = estimated_flow.replace([np.inf, -np.inf], np.nan).dropna()
            if estimated_flow.empty:
                raise RuntimeError("無法計算份額變化")
            series_by_ticker[symbol] = estimated_flow
        except Exception as exc:
            errors.append(f"{symbol}: {exc}")

    if not series_by_ticker:
        raise RuntimeError("；".join(errors) or "所有 ETF 皆無可用份額資料")

    combined = pd.concat(series_by_ticker, axis=1).fillna(0).sum(axis=1).sort_index()
    combined = combined.tail(60)
    if combined.empty:
        raise RuntimeError("ETF 資金流代理序列為空")

    values_mn = combined / 1_000_000
    return {
        "category": category,
        "tickers": list(series_by_ticker),
        "dates": [index.strftime("%Y-%m-%d") for index in values_mn.index],
        "daily_flows_mn": [round(float(value), 2) for value in values_mn.values],
        "flow_1d_mn": round(float(values_mn.tail(1).sum()), 2),
        "flow_1w_mn": round(float(values_mn.tail(5).sum()), 2),
        "flow_1m_mn": round(float(values_mn.tail(21).sum()), 2),
        "period": values_mn.index[-1].strftime("%Y-%m-%d"),
        "value": round(float(values_mn.tail(21).sum()), 2),
        "source": "https://finance.yahoo.com/",
        "source_name": f"Yahoo Finance（{', '.join(series_by_ticker)}）",
        "kind": "ETF 份額變化 × 收盤價之免費資金流代理",
        "errors": errors,
    }


def load_bond_dynamic_data(flow_category: str = "UST") -> dict:
    points, errors = {}, []
    loaders = {
        "treasury_curve": fetch_treasury_curve,
        "us_total_debt": fetch_us_total_debt,
        "em_oas": lambda: fetch_fred_latest("BAMLEMCBPIOAS"),
        "hy_oas": lambda: fetch_fred_latest("BAMLH0A0HYM2"),
        "fund_flow_proxy": lambda: fetch_bond_etf_flow_proxy(flow_category),
    }
    with ThreadPoolExecutor(max_workers=len(loaders)) as pool:
        futures = {pool.submit(loader): key for key, loader in loaders.items()}
        for future in as_completed(futures):
            key = futures[future]
            try:
                points[key] = future.result()
            except Exception as exc:
                errors.append(f"{key}: {exc}")
    return {
        "points": points, "errors": errors,
        "fetched_at": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC"),
    }

@st.cache_data(ttl=3600)
def fetch_live_market_data(ticker_symbol):
    try:
        t = yf.Ticker(ticker_symbol)
        hist = t.history(period="5d")
        if not hist.empty:
            current_price = hist['Close'].iloc[-1]
            prev_price = hist['Close'].iloc[-2]
            change_pct = ((current_price - prev_price) / prev_price) * 100
            return round(current_price, 2), round(change_pct, 2), "🟢 即時數據 (Live)"
    except Exception:
        pass
    return None, None, "🟠 離線預估值 (Cached)"


@st.cache_data(ttl=3600, show_spinner=False)
def fetch_market_history(ticker_symbol: str, period: str = "1y") -> dict:
    """Return validated price history for the selected equity/index ticker."""
    hist = yf.Ticker(ticker_symbol).history(period=period, auto_adjust=True)
    if hist.empty or "Close" not in hist:
        raise RuntimeError(f"Yahoo Finance 無 {ticker_symbol} 歷史價格")
    close = pd.to_numeric(hist["Close"], errors="coerce").dropna()
    if len(close) < 2:
        raise RuntimeError(f"Yahoo Finance {ticker_symbol} 歷史價格不足")
    return {
        "dates": [index.strftime("%Y-%m-%d") for index in close.index],
        "values": [round(float(value), 4) for value in close.values],
        "period": f"{close.index[0].strftime('%Y-%m-%d')}～{close.index[-1].strftime('%Y-%m-%d')}",
        "source": f"https://finance.yahoo.com/quote/{ticker_symbol}",
        "source_name": "Yahoo Finance（市場行情）",
        "kind": "市場交易日收盤價",
    }


@st.cache_data(ttl=21600, show_spinner=False)
def fetch_market_fundamentals(ticker_symbol: str) -> dict:
    """Fetch current market-proxy valuation and derive a transparent EPS forecast index."""
    info = yf.Ticker(ticker_symbol).info or {}
    trailing_pe = _valid_number(info.get("trailingPE"), 0.1, 250)
    forward_pe = _valid_number(info.get("forwardPE"), 0.1, 250)
    direct_growth = _valid_number(info.get("earningsGrowth"), -1, 5)

    if trailing_pe is None and forward_pe is None:
        raise RuntimeError(f"Yahoo Finance 暫無 {ticker_symbol} 的本益比資料")

    implied_growth = None
    forward_eps_index = None
    growth_method = "暫無足夠資料"
    if trailing_pe is not None and forward_pe is not None:
        forward_eps_index = 100 * trailing_pe / forward_pe
        implied_growth = forward_eps_index - 100
        growth_method = "由追蹤 P/E ÷ 預估 P/E 推導的隱含 EPS 成長"
    elif direct_growth is not None:
        implied_growth = direct_growth * 100
        forward_eps_index = 100 + implied_growth
        growth_method = "Yahoo Finance earningsGrowth"

    return {
        "trailing_pe": round(trailing_pe, 2) if trailing_pe is not None else None,
        "forward_pe": round(forward_pe, 2) if forward_pe is not None else None,
        "eps_base_index": 100.0,
        "forward_eps_index": round(forward_eps_index, 2) if forward_eps_index is not None else None,
        "implied_eps_growth": round(implied_growth, 2) if implied_growth is not None else None,
        "growth_method": growth_method,
        "period": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC"),
        "source": f"https://finance.yahoo.com/quote/{ticker_symbol}",
        "source_name": f"Yahoo Finance（{ticker_symbol} 市場代理 ETF）",
    }

def generate_word_report(data_dict):
    doc = Document()
    doc.add_heading("🌐 全球重點市場、總經、融資與期現貨綜合報告", 0)
    
    doc.add_paragraph(f"報告產出時間：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    doc.add_paragraph("本報告包含各市場之總經指標、融資餘額水位、估值及期現貨動向分析。")
    doc.add_paragraph("---")

    for reg_name, markets in data_dict.items():
        doc.add_heading(f"📌 {reg_name}", level=1)
        for m_name, m_data in markets.items():
            doc.add_heading(f"🔹 {m_name}", level=2)
            
            doc.add_paragraph("【總體經濟與估值指標】", style='Intense Quote')
            doc.add_paragraph(f"• 資料更新日期：{m_data['update_date']}")
            doc.add_paragraph(f"• 預估本益比 (P/E)：{m_data['pe']} 倍")
            doc.add_paragraph(f"• GDP 表現：{m_data['gdp']}")
            doc.add_paragraph(f"• CPI 通膨率：{m_data['cpi']}")
            doc.add_paragraph(f"• 政策利率：{m_data['rate']}")
            
            doc.add_paragraph("【近期重要經濟數據公布日程】", style='Intense Quote')
            for item in m_data['calendar']:
                doc.add_paragraph(f"• {item['date']} - {item['event']} (預估/前值: {item['exp']})")
            
            doc.add_paragraph("")

    file_stream = io.BytesIO()
    doc.save(file_stream)
    file_stream.seek(0)
    return file_stream

MARKETS_BY_REGION = {
    "東北亞與大中華市場 (Northeast Asia & Greater China)": {
        "台灣 (TAIEX)": {
            "ticker": "0050.TW", "pe": 21.5, "score": 1.0, 
            "update_date": "2026/08/14",
            "gdp": "實際：12.93% (Q2) | 預估全年：11.05%",
            "cpi": "實際：2.54% | 預估全年：2.40%",
            "rate": "實際：2.00% | 預估：2.00%",
            "mfg_pmi": "實際：55.1 (擴張區間)",
            "svc_pmi": "實際：53.5 (擴張區間)",
            "panic_index_name": "台指選擇權 VIX (VTX) / 壓力分",
            "panic_index_val": "16.2 分 (市場情緒平穩)",
            "panic_index_desc": "VIX 處於歷史中低水準，多頭氣氛濃厚但無過度恐慌。",
            "earnings_text": "受惠 AI 伺服器與半導體先進製程強勁需求，上市櫃公司全年總純益預估年增 22.5%。",
            "earnings_labels": ["2023", "2024", "2025", "2026(預估)"],
            "earnings_history": [2.1, 2.6, 3.1, 3.8],
            "pe_history": [18.2, 19.5, 20.1, 21.5],
            "pe_labels": ["2023", "2024", "2025", "2026(預估)"],
            "trade_quarters": ["2025Q3", "2025Q4", "2026Q1", "2026Q2", "2026Q3(預估)"],
            "export_data": [115.2, 122.5, 128.0, 135.4, 142.0], 
            "import_data": [92.0, 96.5, 99.0, 104.2, 108.5], 
            "trade_desc": "受惠全球 AI 晶片與資通訊產品出口大賺，每季出口額續創歷史新高，季度貿易順差持續擴大。",
            "calendar": [
                {"date": "2026/09/05", "event": "8月消費者物價指數 (CPI)", "exp": "前值 2.54%"},
                {"date": "2026/09/08", "event": "8月外銷訂單與出口統計", "exp": "預估維持雙位數成長"},
                {"date": "2026/09/18", "event": "央行第四季理監事會議 (利率決議)", "exp": "預估維持 2.00%"}
            ],
            "analysis": {
                "基本面": "AI 與高效能運算 (HPC) 需求強勁，半導體供應鏈獲利穩定，出口動能支撐大盤基本盤。",
                "技術面": "短期均線多頭排列，成交量能充沛，但需觀察月線支撐與外資買賣超動向。",
                "情緒面": "投資人情緒樂觀，主要受台股科技權值股表現帶動，對國際變數高度敏感。"
            },
            "flow_title": "台灣市場資金流向（外資、投信、融資與外資空單動向）",
            "flow_desc": "外資在台股期現貨操作受國際半導體風向主導，並同步擴增外資空單與融資餘額水位，投信與 ETF 資金持續挹注高股息及 AI 供應鏈。",
            "flow_x": ['外資現貨買賣超', '投信買賣超', '自營商買賣超', '融資金額變動', '外資空單金額', '外資空單數量'],
            "flow_y": [125.4, 45.2, -12.5, 32.1, -55.2, -2.8],
            "flow_color": ['#2ca02c', '#1f77b4', '#d62728', '#ff7f0e', '#e377c2', '#7f7f7f'],
            "is_taiwan_special": True,
            "tw_margin_x": ["三個月前", "二個月前", "上個月", "本週最新"],
            "tw_margin_y": [4850.2, 5020.8, 5210.5, 5470.5], 
            "tw_futures_x": ["外資現貨買賣超(億)", "外資台指期未平倉口數(百口)", "投信現貨買賣超(億)", "自營商現貨買賣超(億)"],
            "tw_futures_y": [125.4, -285.0, 45.2, -12.5],
        },
        "日本 (Nikkei 225)": {
            "ticker": "^N225", "pe": 16.8, "score": 0.5,
            "update_date": "2026/08/19",
            "gdp": "實際：1.1% (Q2 年化) | 預估全年：0.8%",
            "cpi": "實際：2.8% (通膨持續升溫) | 預估全年：2.5%",
            "rate": "實際：1.00% (日銀維持利率) | 預估：1.25%",
            "mfg_pmi": "實際：51.2 (擴張區間)",
            "svc_pmi": "實際：53.8 (擴張區間)",
            "panic_index_name": "日經 VI (JNIV) 與匯率干預/套利平倉警戒",
            "panic_index_val": "23.5 分 (外匯防線與平倉波動高)",
            "panic_index_desc": "日圓匯率逼近 163-164 歷史防線引發日本財務省與聯手紐約聯準會「匯率檢查」與逾 11 兆規模干預；同時美日利差動態調整牽動 Carry Trade（套利交易）平倉潮。",
            "earnings_text": "2026 年春鬥迎來泡沫經濟後首次連續三年調薪超過 5%（初次統計達 5.26%），擺脫長期通縮結構；東京證交所改革推動企業治理，獲利預估穩健成長。",
            "earnings_labels": ["2023", "2024", "2025", "2026(預估)"],
            "earnings_history": [28.5, 31.2, 33.5, 36.9],
            "pe_history": [14.5, 15.2, 16.0, 16.8],
            "pe_labels": ["2023", "2024", "2025", "2026(預估)"],
            "trade_quarters": ["2025Q3", "2025Q4", "2026Q1", "2026Q2", "2026Q3(預估)"],
            "export_data": [182.0, 188.5, 192.0, 198.0, 204.0], 
            "import_data": [198.0, 202.0, 205.0, 210.0, 215.5], 
            "trade_desc": "日圓匯率劇烈波動牽動進口原油與原物料成本，汽車與自動化機械設備出口受惠海外需求維持穩健季成長。",
            "calendar": [
                {"date": "2026/09/02", "event": "7月失業率與求才倍率 (春鬥勞動市場追蹤)", "exp": "前值 2.5%"},
                {"date": "2026/09/08", "event": "Q2 GDP 修正值與外匯收支", "exp": "預估維持年化 1.1%"},
                {"date": "2026/09/19", "event": "日本央行 (BOJ) 利率決議與總裁記者會", "exp": "預估維持 1.00%，關注後續升息與縮表時程"}
            ],
            "analysis": {
                "基本面": "春鬥薪資顯著調升確立擺脫長期通縮結構，企業治理改革提升股東權益與資本效率。",
                "技術面": "長天期均線震盪築底，受日圓匯率干預動向與 Carry Trade 平倉潮牽動，短線波動較大。",
                "情緒面": "外資長線持續青睞日股結構改善，短線投機資金則高度盯緊日銀與美國利率政策以防範匯率與套利風險。"
            },
            "flow_title": "日本市場資金流向（外資、NISA散戶、融資金額與套利資金）",
            "flow_desc": "海外長線法人與國內 NISA 散戶穩定配置，日銀貨幣政策正常化與信用融資金額變動牽動市場槓桿水位。",
            "flow_x": ['海外法人淨流入', 'NISA散戶流入', '信用融資金額變動', 'Carry Trade套利資金調整'],
            "flow_y": [180.2, 95.0, 28.5, -45.5],
            "flow_color": ['#1f77b4', '#2ca02c', '#ff7f0e', '#d62728'],
            "is_japan_special": True,
            "shunto_years": ["2023", "2024", "2025", "2026(最新)"],
            "shunto_rates": [2.12, 5.10, 5.14, 5.26],
            "intervention_x": ["日圓155防線", "日圓160警戒", "日圓163-164極限防線", "日銀干預/匯率檢查"],
            "intervention_y": [15, 45, 92, 110],
            "jp_margin_x": ["三個月前", "二個月前", "上個月", "本週最新"],
            "jp_margin_y": [4100, 4250, 4420, 4680], 
            "jpy_trend_days": [1, 2, 3, 4, 5, 6, 7],
            "jpy_trend_rate": [152.0, 155.5, 158.2, 161.0, 163.8, 159.5, 160.2],
            "fima_steps": ["持有美債", "FIMA Repo 抵押", "向聯準會換美元", "支撐日圓/避免拋售"],
            "fima_vals": [100, 80, 80, 95]
        },
        "韓國 (KOSPI)": {
            "ticker": "^KS11", "pe": 15.4, "score": 0.0,
            "update_date": "2026/08/18",
            "gdp": "實際：2.3% (Q2) | 預估全年：2.2%",
            "cpi": "實際：2.4% | 預估全年：2.3%",
            "rate": "實際：3.50% | 預估：3.25%",
            "mfg_pmi": "實際：51.0 (擴張區間)",
            "svc_pmi": "實際：51.8 (擴張區間)",
            "panic_index_name": "韓國 Kospi 波動率 (VKOSPI)",
            "panic_index_val": "18.2 分 (情緒平穩)",
            "panic_index_desc": "記憶體晶片 (DRAM/HBM) 週期復甦帶動科技出口。",
            "earnings_text": "受惠記憶體大廠三星與海力士在高頻寬記憶體 (HBM) 的強勁優勢，企業獲利顯著回升。",
            "earnings_labels": ["2023", "2024", "2025", "2026(預估)"],
            "earnings_history": [65, 75, 88, 102],
            "pe_history": [13.5, 14.2, 14.8, 15.4],
            "pe_labels": ["2023", "2024", "2025", "2026(預估)"],
            "trade_quarters": ["2025Q3", "2025Q4", "2026Q1", "2026Q2", "2026Q3(預估)"],
            "export_data": [160.0, 165.0, 171.0, 178.0, 185.0], 
            "import_data": [148.0, 152.0, 157.0, 162.0, 168.0], 
            "trade_desc": "半導體與汽車出口暢旺，每季維持穩定的貿易順差表現。",
            "calendar": [
                {"date": "2026/09/02", "event": "8月 CPI 消費者物價指數", "exp": "前值 2.4%"},
                {"date": "2026/09/11", "event": "韓國央行 (BOK) 利率決議", "exp": "預估維持 3.50%"}
            ],
            "analysis": {
                "基本面": "受惠全球 AI 記憶體硬體需求，企業獲利展望樂觀，官方推動「韓國企業價值提升計畫」。",
                "技術面": "指數在年線與季線附近震盪築底。",
                "情緒面": "外資對韓股操作受科技股財報與匯率波動影響。"
            },
            "flow_title": "韓國市場資金流向（外資、國民年金與信用融資金額）",
            "flow_desc": "外資在電子權值股多空交替，國內機構與散戶信用融資金額同步提供市場流動性。",
            "flow_x": ['外資現貨買賣超', '國民年金基金(NPS)', '散戶信用融資金額', '散戶融券動能'],
            "flow_y": [15.2, 28.0, 14.5, -5.4],
            "flow_color": ['#1f77b4', '#2ca02c', '#ff7f0e', '#d62728'],
            "is_korea_special": True,
            "kr_margin_x": ["三個月前", "二個月前", "上個月", "本週最新"],
            "kr_margin_y": [17.5, 18.2, 19.1, 20.4], 
        },
        "中國 (SSE / 上證指數)": {
            "ticker": "000001.SS", "pe": 12.5, "score": -1.0,
            "update_date": "2026/08/20",
            "gdp": "實際：4.30% (2026 Q2) | IMF 預估：等待自動同步",
            "cpi": "實際：0.5% (2026/07) | IMF 預估：等待自動同步",
            "rate_label": "LPR 貸款市場報價利率",
            "rate": "1年期 3.00%｜5年期以上 3.50%（官方備援值，待網站同步）",
            "mfg_pmi": "實際：49.4 (2026/07，收縮區間)",
            "svc_pmi": "實際：50.2 (2026/07，榮枯線附近)",
            "panic_index_name": "上證指數波動率與政策壓力指標",
            "panic_index_val": "22.0 分 (房市築底與內需觀望)",
            "panic_index_desc": "房地產止跌回穩進度緩慢，以舊換新政策刺激內需，固定資產投資偏向新質生產力。",
            "earnings_text": "房市調整拖累相關產業鏈，但高股息國企與出口製造龍頭表現抗跌，全年企業獲利預估微幅成長 4.5%。",
            "earnings_labels": ["2023", "2024", "2025", "2026(預估)"],
            "earnings_history": [450, 465, 480, 502],
            "pe_history": [11.5, 11.8, 12.1, 12.5],
            "pe_labels": ["2023", "2024", "2025", "2026(預估)"],
            "trade_quarters": ["2025Q3", "2025Q4", "2026Q1", "2026Q2", "2026Q3(預估)"],
            "export_data": [810.0, 830.0, 850.0, 875.0, 900.0], 
            "import_data": [640.0, 655.0, 670.0, 690.0, 710.0], 
            "trade_desc": "儘管內需偏弱且面臨歐美關稅壁壘，新能源車與高科技產品出口強勁，維持龐大貿易順差。",
            "calendar": [
                {"date": "2026/09/09", "event": "8月 CPI 與 PPI 通膨數據", "exp": "預估 CPI 微升至 0.6%"},
                {"date": "2026/09/15", "event": "8月房產銷售、固定資產投資與零售銷售", "exp": "關注房市止跌與以舊換新成效"},
                {"date": "2026/09/20", "event": "中國貸款市場報價利率 (LPR) 決議", "exp": "預估降息 10 基點"}
            ],
            "analysis": {
                "基本面": "房市仍在緩慢築底去庫存；社會消費品零售總額受「以舊換新」補貼政策帶動溫和回溫；固定資產投資則由基建與高技術製造業（新能源、半導體設備）主導，房地產開發投資仍呈年減。",
                "技術面": "上證指數在 2800-3100 區間長期震盪，國家隊資金於關鍵關卡護盤意願濃厚。",
                "情緒面": "投資人信心修復緩慢，高度依賴財政與貨幣政策的強力加碼，資金偏好防禦性高股息資產。"
            },
            "flow_title": "中國市場資金流向（北向資金與國家隊護盤）",
            "flow_desc": "國家隊（如中央匯金等）持續透過寬基 ETF 穩定市場，外資（北向資金）隨政策風向反覆拉鋸。",
            "flow_x": ['國家隊/大基金護盤', '北向資金(外資)', '內資公募基金'],
            "flow_y": [120.0, -35.4, -18.2],
            "flow_color": ['#1f77b4', '#d62728', '#ff7f0e'],
            "is_china_special": True,
            "china_fai_x": ["基礎設施投資", "製造業投資", "高技術產業投資", "房地產開發投資"],
            "china_fai_y": [5.2, 8.5, 10.4, -19.2],
            "china_retail_x": ["商品零售(一般)", "餐飲服務零售", "以舊換新相關(汽車/家電)", "整體社會零售總額"],
            "china_retail_y": [0.3, 4.2, 2.5, 0.6],
            "china_property_x": ["房地產開發投資", "新建商品房銷售面積", "房屋新開工面積", "商品房待售面積(庫存)"],
            "china_property_y": [-19.2, -11.8, -24.0, 15.2],
            "macro_savings_countries": ["台灣", "日本", "韓國", "中國"],
            "macro_savings_rates": [41.2, 30.5, 35.8, 45.6],
            "china_new_quality_x": ["新一代信息技術", "高端裝備製造", "新材料", "生物醫藥", "新能源汽車/綠色環保"],
            "china_new_quality_y": [18.5, 15.2, 12.8, 10.5, 22.4],
        },
        "香港 (Hang Seng)": {
            "ticker": "^HSI", "pe": 9.2, "score": -0.5,
            "update_date": "2026/08/18",
            "gdp": "實際：2.8% (Q2) | 預估全年：2.8%",
            "cpi": "實際：1.5% | 預估全年：1.8%",
            "rate": "實際：5.25% (連動美息) | 預估：4.75%",
            "mfg_pmi": "實際：49.8 (收縮邊緣)",
            "svc_pmi": "實際：51.2 (擴張區間)",
            "panic_index_name": "恆生指數波動率 (VHS)",
            "panic_index_val": "24.2 分 (評價極低但波動敏感)",
            "panic_index_desc": "受美中地緣政治與港幣聯匯制度高利率影響，評價處於歷史極低水準。",
            "earnings_text": "大型互聯網科技股（騰訊、阿里等）積極執行庫藏股並優化成本，獲利修復但估值受壓。",
            "earnings_labels": ["2023", "2024", "2025", "2026(預估)"],
            "earnings_history": [180, 192, 205, 222],
            "pe_history": [8.5, 8.8, 9.0, 9.2],
            "pe_labels": ["2023", "2024", "2025", "2026(預估)"],
            "trade_quarters": ["2025Q3", "2025Q4", "2026Q1", "2026Q2", "2026Q3(預估)"],
            "export_data": [110.0, 113.0, 116.0, 120.0, 124.0], 
            "import_data": [125.0, 128.0, 131.0, 135.0, 139.0], 
            "trade_desc": "作為國際轉口貿易樞紐，每季進出口總額隨全球貿易大環境溫和波動。",
            "calendar": [
                {"date": "2026/09/04", "event": "8月 S&P Global 香港 PMI", "exp": "預估維持 51 左右"},
                {"date": "2026/09/18", "event": "香港金融管理局 (HKMA) 利率跟進", "exp": "預估隨美聯儲降息 25 基點"}
            ],
            "analysis": {
                "基本面": "本益比僅約 9 倍，評價面在全球主要市場中極具吸引力，但流動性與信心需時間恢復。",
                "技術面": "恆生指數在萬七、萬八關卡反覆築底，等待催化劑突破。",
                "情緒面": "外資配置比例偏低，南向資金為港股主要流動性支援來源。"
            },
            "flow_title": "香港市場資金流向（南向資金與國際外资）",
            "flow_desc": "中國內地資金透過港股通（南向資金）持續淨買入高股息與科技股。",
            "flow_x": ['南向資金(港股通淨買入)', '國際外資法人', '本地資金流向'],
            "flow_y": [95.4, -28.0, 12.5],
            "flow_color": ['#2ca02c', '#d62728', '#1f77b4'],
        }
    },
    "新興亞洲與拉丁市場 (Emerging Asia & LatAm)": {
        "印度 (India / INDA)": {
            "ticker": "INDA", "pe": 23.5, "score": 1.5,
            "update_date": "2026/08/18",
            "gdp": "實際：6.8% (Q2) | 預估全年：6.5%",
            "cpi": "實際：3.8% | 預估全年：4.0%",
            "rate": "實際：6.50% | 預估：6.25%",
            "mfg_pmi": "實際：58.1 (強勁擴張)",
            "svc_pmi": "實際：60.2 (高速擴張)",
            "panic_index_name": "印度國家證交所 VIX (INDIA VIX)",
            "panic_index_val": "14.2 分 (情緒穩定)",
            "panic_index_desc": "內需消費與基礎建設強勁，股市波動率處於安全常態。",
            "earnings_text": "受惠龐大青年紅利、數位化轉型與基礎建設大投資，企業獲利預估維持 15% 以上高成長。",
            "earnings_labels": ["2023", "2024", "2025", "2026(預估)"],
            "earnings_history": [105, 122, 140, 162],
            "pe_history": [21.0, 22.0, 22.8, 23.5],
            "pe_labels": ["2023", "2024", "2025", "2026(預估)"],
            "trade_quarters": ["2025Q3", "2025Q4", "2026Q1", "2026Q2", "2026Q3(預估)"],
            "export_data": [110.0, 115.0, 120.0, 126.0, 132.0], 
            "import_data": [165.0, 172.0, 178.0, 185.0, 192.0], 
            "trade_desc": "科技服務與電子產品出口逐季成長，但進口原油與資本財使貿易維持逆差，內需內循環動能強。",
            "calendar": [
                {"date": "2026/09/02", "event": "8月製造業與服務業 PMI", "exp": "維持 58 以上"},
                {"date": "2026/09/12", "event": "8月消費者物價指數 (CPI)", "exp": "預估 3.8%左右"},
                {"date": "2026/09/30", "event": "印度央行 (RBI) 利率決議", "exp": "預估維持 6.50%"}
            ],
            "analysis": {
                "基本面": "全球供應鏈轉移受惠國，基礎建設與製造業在地化（Make in India）成效顯著。",
                "技術面": "中長期多頭格局明確，各均線穩步向上，拉回皆為買點。",
                "情緒面": "國內散戶基金定期定額（SIP）資金龐大，提供市場極佳下檔支撐力道。"
            },
            "flow_title": "印度市場資金流向（外資FII與本土機構DII）",
            "flow_desc": "本土機構投資人（DII）持續透過月度定期定額強力買超，抵銷外資（FII）的短期調節。",
            "flow_x": ['本土機構(DII)買超', '外資(FII)買賣超', '散戶SIP定期定額', '主權與退休基金配置'],
            "flow_y": [145.2, -22.5, 185.0, 42.0],
            "flow_color": ['#2ca02c', '#d62728', '#1f77b4', '#ff7f0e'],
        },
        "印尼 (Indonesia / IDX)": {
            "ticker": "EIDO", "pe": 15.2, "score": 0.5,
            "update_date": "2026/08/18",
            "gdp": "實際：5.0% (Q2) | 預估全年：5.1%",
            "cpi": "實際：2.5% | 預估全年：2.8%",
            "rate": "實際：6.00% | 預估：5.75%",
            "mfg_pmi": "實際：51.5 (擴張區間)",
            "svc_pmi": "實際：52.8 (擴張區間)",
            "panic_index_name": "雅加達綜合指數波動與利差評分",
            "panic_index_val": "18.5 分 (波動平穩)",
            "panic_index_desc": "原物料出口受國際大宗商品行情支撐，匯率保持穩定。",
            "earnings_text": "受惠鎳礦等電動車供應鏈下游加工產業政策，企業獲利穩健增長。",
            "earnings_labels": ["2023", "2024", "2025", "2026(預估)"],
            "earnings_history": [45, 49, 53, 58],
            "pe_history": [14.0, 14.5, 14.8, 15.2],
            "pe_labels": ["2023", "2024", "2025", "2026(預估)"],
            "trade_quarters": ["2025Q3", "2025Q4", "2026Q1", "2026Q2", "2026Q3(預估)"],
            "export_data": [68.0, 71.0, 73.5, 76.0, 79.0], 
            "import_data": [58.0, 60.5, 62.0, 64.5, 67.0], 
            "trade_desc": "受惠煤炭、棕櫚油與下游化鎳產品出口，每季維持穩定貿易順差。",
            "calendar": [
                {"date": "2026/09/03", "event": "8月 CPI 與核心通膨", "exp": "前值 2.5%"},
                {"date": "2026/09/17", "event": "印尼央行 (BI) 利率決議", "exp": "預估維持 6.00%"}
            ],
            "analysis": {
                "基本面": "內需龐大，天然資源下游化政策成功吸引外人直接投資 (FDI)。",
                "技術面": "震盪盤堅走勢，尋求季線支撐。",
                "情緒面": "外資配置比重中性，內資與商品行情主導盤勢。"
            },
            "flow_title": "印尼市場資金流向（外資與商品關聯資金）",
            "flow_desc": "國際商品期貨與資源型基金隨大宗商品行情動態調整印尼股市部位。",
            "flow_x": ['外資淨流入', '在地企業集團買盤', '資源原物料基金'],
            "flow_y": [15.4, 32.1, 12.0],
            "flow_color": ['#1f77b4', '#2ca02c', '#ff7f0e'],
        },
        "巴西 (Brazil / EWZ)": {
            "ticker": "EWZ", "pe": 8.5, "score": -0.5,
            "update_date": "2026/08/18",
            "gdp": "實際：2.5% (Q2) | 預估全年：2.2%",
            "cpi": "實際：4.2% | 預估全年：3.9%",
            "rate": "實際：10.50% | 預估：10.00%",
            "mfg_pmi": "實際：52.5 (擴張區間)",
            "svc_pmi": "實際：53.4 (擴張區間)",
            "panic_index_name": "巴西聖保羅指數波動率 (IBOVESPA VIX)",
            "panic_index_val": "24.5 分 (高息與通膨雜音)",
            "panic_index_desc": "高利率水準抑制部分內需，但原物料出口企業現金流極佳。",
            "earnings_text": "受惠農產、礦業（淡水河谷）與石油巨頭（巴西石油）高股息發放，本益比極低且殖利率誘人。",
            "earnings_labels": ["2023", "2024", "2025", "2026(預估)"],
            "earnings_history": [85, 88, 92, 98],
            "pe_history": [7.8, 8.0, 8.2, 8.5],
            "pe_labels": ["2023", "2024", "2025", "2026(預估)"],
            "trade_quarters": ["2025Q3", "2025Q4", "2026Q1", "2026Q2", "2026Q3(預估)"],
            "export_data": [88.0, 91.0, 94.0, 97.0, 100.5], 
            "import_data": [62.0, 64.0, 66.0, 68.5, 71.0], 
            "trade_desc": "鐵礦砂、大豆、肉類與原油出口額龐大，每季享有高額貿易順差。",
            "calendar": [
                {"date": "2026/09/03", "event": "Q2 GDP 修正與細項", "exp": "預估年增 2.5%"},
                {"date": "2026/09/18", "event": "巴西央行 (BCB) 利率會議", "exp": "預估維持或小幅調整 10.50%"}
            ],
            "analysis": {
                "基本面": "原物料出口大國，企業評價面（P/E 僅 8 倍左右）極具防禦與高股息吸引力。",
                "技術面": "低檔區間震盪，受美元強弱與國際商品價格高度連動。",
                "情緒面": "國際資金對拉美政經政策與財政赤字議題保持警戒，情緒審慎樂觀。"
            },
            "flow_title": "巴西市場資金流向（國際商品資金與外資配置）",
            "flow_desc": "高利率吸引國際固定收益套利資金，股市則隨原物料出口行情波動。",
            "flow_x": ['外資股票淨流入', '固定收益套利資金', '本地機構法人'],
            "flow_y": [-8.2, 54.0, 22.5],
            "flow_color": ['#d62728', '#2ca02c', '#1f77b4'],
        }
    },
    "大洋洲市場 (Oceania Markets)": {
        "澳洲 (ASX 200)": {
            "ticker": "^AXJO", "pe": 16.5, "score": 1.0,
            "update_date": "2026/08/19",
            "gdp": "實際：1.5% (Q2) | 預估全年：1.8%",
            "cpi": "實際：3.8% | 預估全年：3.2%",
            "rate": "實際：4.35% (RBA Rate) | 預估：4.10%",
            "mfg_pmi": "實際：50.2 (榮枯線附近)",
            "svc_pmi": "實際：52.4 (擴張區間)",
            "panic_index_name": "澳洲 ASX 波動率指數 (A-VIX)",
            "panic_index_val": "15.0 分 (市場氣氛穩健)",
            "panic_index_desc": "受惠全球金屬礦產與能源需求，大型四大銀行與礦業巨頭（BHP/Rio Tinto）營運穩健，高殖利率提供強大下檔支撐。",
            "earnings_text": "受全球鐵礦砂、煤炭與黃金等原物料價格震盪及國內銀行資產品質影響，企業獲利預估穩定成長 5.2%。",
            "earnings_labels": ["2023", "2024", "2025", "2026(預估)"],
            "earnings_history": [95, 98, 103, 108],
            "pe_history": [15.2, 15.8, 16.1, 16.5],
            "pe_labels": ["2023", "2024", "2025", "2026(預估)"],
            "trade_quarters": ["2025Q3", "2025Q4", "2026Q1", "2026Q2", "2026Q3(預估)"],
            "export_data": [112.0, 115.0, 118.0, 122.0, 126.0], 
            "import_data": [85.0, 87.0, 89.0, 92.0, 95.0], 
            "trade_desc": "鐵礦砂、液化天然氣 (LNG) 與農產出口強勁，每季維持穩定的龐大貿易順差。",
            "calendar": [
                {"date": "2026/09/02", "event": "Q2 GDP 經濟成長率報告", "exp": "預估年增 1.5%"},
                {"date": "2026/09/15", "event": "澳洲央行 (RBA) 貨幣政策會議", "exp": "預估維持利率 4.35%"}
            ],
            "analysis": {
                "基本面": "資源出口國優勢明顯，勞動市場維持韌性，通膨緩步回落中。",
                "技術面": "ASX 200 指數於歷史高點區間震盪盤堅，多頭架構穩固。",
                "情緒面": "外資與本地退休金（Superannuation）資金配置穩定，防禦屬性佳。"
            },
            "flow_title": "澳洲市場資金流向（退休金Super與外資配置）",
            "flow_desc": "澳洲龐大的強制性退休金 (Superannuation) 資金每月穩定流入股市，搭配國際原物料配置資金。",
            "flow_x": ['本地退休金(Super)固定流入', '礦業與能源長線資金', '國際外資法人'],
            "flow_y": [125.0, 45.2, 18.5],
            "flow_color": ['#2ca02c', '#1f77b4', '#ff7f0e'],
        }
    },
    "債券市場 (Fixed Income Markets)": {
        "美國公債 (US Treasuries)": {
            "ticker": "IEF", "pe": 0, "score": 1.0,
            "update_date": "2026/08/19",
            "gdp": "N/A (債券市場)", "cpi": "實際：3.4%", "rate": "實際：3.60% (Fed 政策利率)",
            "mfg_pmi": "N/A", "svc_pmi": "N/A",
            "panic_index_name": "MOVE 債市恐慌指數",
            "panic_index_val": "88.5 分 (溫和波動)",
            "panic_index_desc": "隨降息預期明朗化，債市波動率維持於常態區間。",
            "earnings_text": "固定收益資產，透過票息與資本利得獲取報酬。",
            "trade_quarters": [],
            "export_data": [], "import_data": [],
            "trade_desc": "美國公債為全球無風險資產標竿，流動性與每季發債規模為市場焦點。",
            "calendar": [
                {"date": "2026/09/05", "event": "美國非農就業報告", "exp": "影響長短天期殖利率"},
                {"date": "2026/09/17", "event": "聯準會 FOMC 利率決議", "exp": "預估降息 25 基點"}
            ],
            "analysis": {
                "基本面": "通膨朝 2% 目標溫和回落，聯準會進入降息循環，長端殖利率具備向下空間。",
                "技術面": "債券價格在季線上方打底完成，中長天期公債呈現多頭排列。",
                "情緒面": "資金持續由貨幣市場基金 (MMF) 轉進鎖定中長天期公債高殖利率。"
            },
            "flow_title": "美國公債市場資金流向與天期配置",
            "flow_desc": "長天期美債 ETF (如 TLT/IEF) 持續吸引避險與資產配置買盤。",
            "flow_x": ['短天期公債(1-3Y)', '中天期公債(7-10Y)', '長天期公債(20Y+)'],
            "flow_y": [-12.5, 85.4, 142.0],
            "flow_color": ['#7f7f7f', '#1f77b4', '#2ca02c'],
            "is_bond_special": True,
            "bond_type": "UST",
            "curve_x": ["1M", "3M", "6M", "1Y", "2Y", "3Y", "5Y", "7Y", "10Y", "20Y", "30Y"],
            "curve_y": [5.10, 4.85, 4.50, 4.25, 4.15, 3.95, 3.82, 3.80, 3.85, 3.98, 4.02],
            "curve_scenarios": {
                "目前即時曲線 (Current)": [5.10, 4.85, 4.50, 4.25, 4.15, 3.95, 3.82, 3.80, 3.85, 3.98, 4.02],
                "三個月前曲線 (3M Ago)": [5.35, 5.20, 5.05, 4.80, 4.65, 4.45, 4.30, 4.25, 4.32, 4.45, 4.50],
                "一年期高利率倒掛期 (1Y Ago / Peak)": [5.50, 5.40, 5.30, 5.05, 4.85, 4.70, 4.55, 4.50, 4.48, 4.60, 4.65],
                "預估降息循環終點 (Projected End)": [3.50, 3.25, 3.00, 2.85, 2.75, 2.80, 2.95, 3.10, 3.25, 3.45, 3.60]
            },
            "metrics_x": ["存續期間 (Duration)", "信用利差 (Spread)", "實質利率 (Real Yield)", "違約率 (Default Rate)", "OAS (選擇權調整)"],
            "metrics_y": [7.2, 0.0, 1.45, 0.0, 0.0],
            "bond_desc": "目前美國公債殖利率曲線已由過去的高利率倒掛逐步恢復正常正斜率。透過上方多情境曲線比較，可清楚觀察短天期（受政策利率主導）與長天期（反映經濟成長與通膨預期）隨時間推進的動態變遷。",
            "ust_total_debt": "$35.25 兆美元",
            "ust_total_desc": "美國公債總發行流通規模持續攀升，受聯準會縮表（QT）與財政部頻繁發債影響，總額維持歷史高檔。",
            "ust_flow_countries": ["日本", "中國", "英國", "加勒比海金融中心", "其他海外官方/法人"],
            "ust_flow_amounts": [1128.0, 775.4, 742.1, 415.2, 850.0],
            "ust_flow_desc": "依據美國財政部 TIC 報告，日本與中國為前兩大海外債權國，近期整體海外資金在美債降息循環預期下呈現動態調整。",
            "ust_change_countries": ["日本", "中國", "英國", "加勒比海金融中心", "比利時", "愛爾蘭", "盧森堡"],
            "ust_change_amounts": [14.2, -8.5, 21.0, 12.3, -4.1, 9.5, 6.2],
            "ust_change_desc": "依據最新TIC國際資本流動數據，統計主要國家與地區近三個月持有美國公債之增減變動金額.",
            # 新增的債券資金流向與影響力矩陣資料
            "bond_flow_data": {
                "labels": ["長債", "短債", "投資級", "高收益"],
                "net_flow": [150, -50, 80, 20],
                "colors": ['#1f77b4', '#d62728', '#2ca02c', '#ff7f0e']
            },
            "cost_impact_data": {
                "labels": ["長天期公債", "非投資等級債"],
                "impact_score": [8, 9]
            }
        },
        "新興市場債 (Emerging Market Bonds)": {
            "ticker": "EMB", "pe": 0, "score": 0.5,
            "update_date": "2026/08/18",
            "gdp": "N/A", "cpi": "綜合均值：3.8%", "rate": "隨各國央行寬鬆調整",
            "mfg_pmi": "N/A", "svc_pmi": "N/A",
            "panic_index_name": "新興市場債券利差壓力分",
            "panic_index_val": "18.5 分 (氣氛平穩)",
            "panic_index_desc": "美元指數回落減輕新興市場主權債償債壓力。",
            "earnings_text": "新興市場美元主權債與當地貨幣債收益率。",
            "trade_quarters": [],
            "export_data": [], "import_data": [],
            "trade_desc": "新興國家美元主權債提供較高美元收益率，受聯準會降息與商品行情連動。",
            "calendar": [
                {"date": "2026/09/12", "event": "主要新興國家通膨與利率會議", "exp": "維持貨幣穩定"},
                {"date": "2026/09/17", "event": "聯準會降息落地效應", "exp": "利好新興債資金回流"}
            ],
            "analysis": {
                "基本面": "多數新興國家通膨受控，隨著美國聯準會降息，新興市場債享有高殖利率吸引力。",
                "技術面": "呈現中長期箱型走勢，下方有高票息支撐。",
                "情緒面": "外資對新興主權債配置意願隨美元走弱而逐步回溫。"
            },
            "flow_title": "新興市場債資金流向與區域配置",
            "flow_desc": "美元主權債 ETF (EMB) 獲國際資金小幅淨流入。",
            "flow_x": ['拉美美元主權債', '亞洲新興主權債', '歐非中東(EMEA)債'],
            "flow_y": [25.4, 42.1, 12.8],
            "flow_color": ['#1f77b4', '#2ca02c', '#ff7f0e'],
            "is_bond_special": True,
            "bond_type": "EM",
            "curve_x": ["1Y", "3Y", "5Y", "10Y", "30Y"],
            "curve_y": [6.2, 5.9, 5.8, 6.1, 6.5],
            "metrics_x": ["存續期間 (Duration)", "信用利差 (Spread)", "實質利率 (Real Yield)", "違約率 (Default Rate)", "OAS (選擇權調整)"],
            "metrics_y": [6.8, 2.85, 2.30, 1.8, 310],
            "bond_desc": "新興市場債殖利率曲線維持平緩向上。存續期間約 6.8 年，信用利差約 285 bps，違約率 1.8%，OAS 約 310 個基點，兼具高收益與匯率分散效果。",
            "bond_flow_data": {
                "labels": ["拉美債", "亞洲債", "EMEA債"],
                "net_flow": [40, 75, 25],
                "colors": ['#1f77b4', '#2ca02c', '#ff7f0e']
            },
            "cost_impact_data": {
                "labels": ["新興主權債", "當地貨幣債"],
                "impact_score": [6, 7]
            }
        },
        "非投資等級債 (High Yield Bonds / Junk Bonds)": {
            "ticker": "HYG", "pe": 0, "score": -0.5,
            "update_date": "2026/08/18",
            "gdp": "N/A", "cpi": "N/A", "rate": "美國高收益債平均殖利率約 7.5%",
            "mfg_pmi": "N/A", "svc_pmi": "N/A",
            "panic_index_name": "美國高收益債信用利差指數",
            "panic_index_val": "345 bps (利差處於歷史偏低區間)",
            "panic_index_desc": "經濟軟著陸預期強烈，信用風險低，無恐慌性拋售。",
            "earnings_text": "非投資等級（垃圾債）發行企業之現金流與利息保障倍數。",
            "trade_quarters": [],
            "export_data": [], "import_data": [],
            "trade_desc": "高收益債提供高額票息，但對企業信用與經濟景氣循環高度敏感。",
            "calendar": [
                {"date": "2026/09/05", "event": "美國就業與信用評等機構違約率月報", "exp": "預估違約率持平"},
                {"date": "2026/09/17", "event": "聯準會利率決議", "exp": "融資成本下降利好高收益債"}
            ],
            "analysis": {
                "基本面": "企業獲利保持韌性，再融資風險延後，違約率低於長期平均。",
                "技術面": "高收益債 ETF (HYG) 價格在高檔震盪，利差處於收斂極致區間。",
                "情緒面": "市場追求高殖利率 (Yield Hunt) 意願仍在，風險偏好溫和。"
            },
            "flow_title": "非投資等級債資金流向與信評分佈",
            "flow_desc": "資金 in BB 級與 B 級高收益債之間尋求高息回報。",
            "flow_x": ['BB級(中高品質)', 'B級(中等風險)', 'CCC級及以下(高風險)'],
            "flow_y": [68.2, 35.4, -14.2],
            "flow_color": ['#2ca02c', '#ff7f0e', '#d62728'],
            "is_bond_special": True,
            "bond_type": "HY",
            "curve_x": ["1Y", "3Y", "5Y", "7Y", "10Y"],
            "curve_y": [7.8, 7.5, 7.3, 7.4, 7.6],
            "metrics_x": ["存續期間 (Duration)", "信用利差 (Spread)", "實質利率 (Real Yield)", "違約率 (Default Rate)", "OAS (選擇權調整)"],
            "metrics_y": [4.1, 3.45, 3.90, 2.4, 345],
            "bond_desc": "非投資等級債存續期間較短（約 4.1 年）。信用利差與 OAS 均在 345 個基點附近，全年預估違約率約 2.4%，票息收益吸引力強。",
            "bond_flow_data": {
                "labels": ["BB級", "B級", "CCC級"],
                "net_flow": [90, 40, -20],
                "colors": ['#2ca02c', '#ff7f0e', '#d62728']
            },
            "cost_impact_data": {
                "labels": ["美國高收益債", "歐洲高收益債"],
                "impact_score": [9, 8]
            }
        }
    },
    "歐洲市場 (European Markets)": {
        "英國 (FTSE 100)": {
            "ticker": "^FTSE", "pe": 12.2, "score": 0.0,
            "update_date": "2026/08/18",
            "gdp": "實際：0.6% (Q2) | 預估全年：1.0%",
            "cpi": "實際：2.2% | 預估全年：2.1%",
            "rate": "實際：4.75% (BOE Rate) | 預估：4.50%",
            "mfg_pmi": "實際：49.5 (收縮邊緣)",
            "svc_pmi": "實際：52.5 (擴張區間)",
            "panic_index_name": "英國富時波動率 (VFTSE)",
            "panic_index_val": "16.5 分 (市場氣氛平穩)",
            "panic_index_desc": "英國央行循序漸進降息，國際能源與金融股權重提供防禦支撐。",
            "earnings_text": "受惠大型跨國能源、原物料與金融股高股息派發，企業獲利表現穩健。",
            "earnings_labels": ["2023", "2024", "2025", "2026(預估)"],
            "earnings_history": [120, 125, 131, 138],
            "pe_history": [11.0, 11.5, 11.8, 12.2],
            "pe_labels": ["2023", "2024", "2025", "2026(預估)"],
            "trade_quarters": ["2025Q3", "2025Q4", "2026Q1", "2026Q2", "2026Q3(預估)"],
            "export_data": [130.0, 133.0, 136.0, 140.0, 144.0], 
            "import_data": [150.0, 153.0, 156.0, 160.0, 164.0], 
            "trade_desc": "服務貿易順差部分抵消商品貿易逆差，整體進出口貿易維持穩定。",
            "calendar": [
                {"date": "2026/09/03", "event": "8月 S&P Global 英國服務業 PMI", "exp": "預估 52.5"},
                {"date": "2026/09/17", "event": "英國 8 月 CPI 通膨數據", "exp": "預估維持 2.2%"}
            ],
            "analysis": {
                "基本面": "英國經濟擺脫停滯陰霾，通膨回落至央行目標附近，企業評價具高股息優勢。",
                "技術面": "富時 100 指數於高檔區間箱型整理，波動相對美歐主要指數溫和。",
                "情緒面": "外資對英股評價偏向防禦與價值型配置。"
            },
            "flow_title": "英國市場資金流向（國際機構與防禦資金）",
            "flow_desc": "國際防禦型資金與退休基金持續流入高殖利率能源與金融權值股。",
            "flow_x": ['跨國機構防禦資金', '能源與金融權值買盤', '本地散戶配置'],
            "flow_y": [45.2, 38.0, 8.5],
            "flow_color": ['#1f77b4', '#2ca02c', '#ff7f0e'],
        },
        "法國 (CAC 40)": {
            "ticker": "^FCHI", "pe": 13.8, "score": -0.5,
            "update_date": "2026/08/18",
            "gdp": "實際：0.3% (Q2) | 預估全年：0.8%",
            "cpi": "實際：2.1% | 預估全年：2.0%",
            "rate": "實際：2.75% (ECB Rate) | 預估：2.50%",
            "mfg_pmi": "實際：48.2 (收縮區間)",
            "svc_pmi": "實際：50.5 (榮枯線附近)",
            "panic_index_name": "法國 CAC 波動率與政治財政利差分",
            "panic_index_val": "22.5 分 (財政赤字與政局觀望)",
            "panic_index_desc": "法國公債 (OAT) 與德國公債利差受國內財政與國會動態牽動，奢侈品與工業股表現分化。",
            "earnings_text": "受全球奢侈品需求放緩與汽車產業競爭影響，CAC 40 頂級奢侈品巨頭獲利增長面臨高基期考驗。",
            "earnings_labels": ["2023", "2024", "2025", "2026(預估)"],
            "earnings_history": [160, 168, 175, 184],
            "pe_history": [12.5, 13.0, 13.4, 13.8],
            "pe_labels": ["2023", "2024", "2025", "2026(預估)"],
            "trade_quarters": ["2025Q3", "2025Q4", "2026Q1", "2026Q2", "2026Q3(預估)"],
            "export_data": [170.0, 174.0, 178.0, 183.0, 188.0], 
            "import_data": [180.0, 184.0, 188.0, 193.0, 198.0], 
            "trade_desc": "航空航太、精品與農產品出口穩健，但進口能源與工業製品使貿易略有逆差。",
            "calendar": [
                {"date": "2026/09/05", "event": "法國 7 月工業生產指數", "exp": "前值月增 -0.2%"},
                {"date": "2026/09/11", "event": "歐洲央行 (ECB) 利率決議", "exp": "預估降息 25 基點"}
            ],
            "analysis": {
                "基本面": "經濟成長平緩，財政赤字議題受歐盟與市場審視，歐洲央行降息將有助減輕融資成本。",
                "技術面": "CAC 40 指數在關鍵均線附近震盪,受宏觀政治與外銷龍頭財報牽動。",
                "情緒面": "投資人對歐洲財政紀律與全球終端消費動能保持觀望態度。"
            },
            "flow_title": "法國市場資金流向（國際精品法人與公債配置）",
            "flow_desc": "國際資金在頂級奢侈品巨頭與法國公債 (OAT) 避險需求間進行動態調整。",
            "flow_x": ['跨國精品與工業股', '法國主權債(OAT)配置', '歐元區避險資金'],
            "flow_y": [25.4, 42.0, -12.5],
            "flow_color": ['#1f77b4', '#2ca02c', '#d62728'],
        },
        "德國 (DAX Index)": {
            "ticker": "^GDAXI", "pe": 14.5, "score": 0.0,
            "update_date": "2026/08/06",
            "gdp": "實際：0.3% | 預估全年：0.5%",
            "cpi": "實際：2.2% | 預估全年：2.0%",
            "rate": "實際：2.75% (ECB Rate) | 預估：2.50%",
            "mfg_pmi": "實際：48.5 (收縮區間)",
            "svc_pmi": "實際：51.0 (微幅擴張)",
            "panic_index_name": "德國 DAX 波動率 (VDAX)",
            "panic_index_val": "17.8 分 (情緒穩定)",
            "panic_index_desc": "歐洲央行降息預期提供支撐，VDAX 保持常態平穩區間。",
            "earnings_text": "受歐洲製造業景氣復甦緩慢影響，汽車與工業大廠獲利面臨壓力，預估企業獲利年增 6.5%。",
            "earnings_labels": ["2023", "2024", "2025", "2026(預估)"],
            "earnings_history": [145, 150, 156, 166],
            "pe_history": [13.2, 13.8, 14.2, 14.5],
            "pe_labels": ["2023", "2024", "2025", "2026(預估)"],
            "trade_quarters": ["2025Q3", "2025Q4", "2026Q1", "2026Q2", "2026Q3(預估)"],
            "export_data": [405.0, 412.0, 420.0, 430.0, 442.0], 
            "import_data": [365.0, 370.0, 378.0, 385.0, 395.0], 
            "trade_desc": "作為歐洲出口火車頭，汽車與機械設備每季出口面臨全球需求放緩與競爭壓力。",
            "calendar": [
                {"date": "2026/09/03", "event": "德國 7 月工廠訂單與零售銷售", "exp": "預估月增 -0.5%"},
                {"date": "2026/09/10", "event": "德國 8 月 CPI 終值", "exp": "前值 2.2%"},
                {"date": "2026/09/11", "event": "歐洲央行 (ECB) 利率決議", "exp": "預估降息 25 個基點至 2.50%"}
            ],
            "analysis": {
                "基本面": "歐洲經濟成長力道偏弱，製造業受能源轉型與出口需求放緩影響，歐洲央行維持寬鬆貨幣政策。",
                "技術面": "德國 DAX 指數在歷史高點附近區間震盪整理，技術面中性偏多。",
                "情緒面": "歐洲法人對地緣政治與財政紀律保持關注，資金配置相對謹慎。"
            },
            "flow_title": "歐洲市場資金流向（外資法人與歐洲機構配置）",
            "flow_desc": "國際資金在歐洲主要權值股與防禦型類股間尋找投資機會，歐洲央行降息預期提供下方支撐。",
            "flow_x": ['歐洲大型權值股', '德國主權與企業債', '跨國避險資金'],
            "flow_y": [85.4, 78.2, -15.5],
            "flow_color": ['#1f77b4', '#2ca02c', '#ff7f0e'],
        }
    },
    "美洲市場 (Americas)": {
        "美國 (S&P 500)": {
            "ticker": "SPY", "pe": 24.8, "score": 2.5,
            "update_date": "2026/08/12",
            "gdp": "實際：2.2% (Q2) | 預估全年：1.8%",
            "cpi": "實際：3.4% | 預估全年：3.4%",
            "rate": "實際：3.60% | 預估：3.50%",
            "mfg_pmi": "實際：52.8 (擴張區間)",
            "svc_pmi": "實際：54.5 (強勁擴張)",
            "panic_index_name": "芝加哥期權交易所 VIX 恐慌指數",
            "panic_index_val": "14.8 分 (低度恐慌 / 樂觀)",
            "panic_index_desc": "VIX 處於相對低檔，市場對經濟軟著陸與降息預期充滿信心。",
            "earnings_text": "受惠大型科技巨頭在人工智慧與雲端服務的強勁營收，標普 500 企業預估獲利年增 12.8%。",
            "earnings_labels": ["2023", "2024", "2025", "2026(預估)"],
            "earnings_history": [2.2, 2.45, 2.7, 3.05],
            "pe_history": [20.5, 22.2, 23.8, 24.8],
            "pe_labels": ["2023", "2024", "2025", "2026(預估)"],
            "trade_quarters": ["2025Q3", "2025Q4", "2026Q1", "2026Q2", "2026Q3(預估)"],
            "export_data": [760.0, 780.0, 805.0, 830.0, 855.0], 
            "import_data": [955.0, 975.0, 1000.0, 1030.0, 1060.0], 
            "trade_desc": "內需強勁帶動每季進口持續大於出口，貿易逆差反映美國消費與科技產品的強大吸金力。",
            "calendar": [
                {"date": "2026/09/04", "event": "8月 ADP 就業報告 (小非農)", "exp": "預估新增 14 萬人"},
                {"date": "2026/09/05", "event": "8月美國非農就業報告 (NFP)", "exp": "預估新增 15 萬人"},
                {"date": "2026/09/17", "event": "聯準會 (FOMC) 利率決議與經濟預測", "exp": "市場定價降息 25 基點"}
            ],
            "analysis": {
                "基本面": "企業獲利持續成長，勞動力市場穩健，經濟展現韌性，通膨數據逐步回落。",
                "技術面": "強勢多頭格局，各期均線向上發散，但需注意指標過熱後的短線修正風險。",
                "情緒面": "貪婪指數處於高位，市場對降息路徑充滿信心，但對利多消息的鈍化值得留意。"
            },
            "flow_title": "美國市場資金流向（美股 ETF、科技股與貨幣市場基金）",
            "flow_desc": "資金在科技巨頭與防禦型類股間動態輪動，MMF 規模在高檔徘徊等待降息落地。",
            "flow_x": ['美股大型科技ETF', '金融股基金', '防禦型類股', '貨幣市場基金(MMF)'],
            "flow_y": [210.5, 45.0, 32.4, -40.2],
            "flow_color": ['#1f77b4', '#2ca02c', '#aec7e8', '#ff7f0e'],
        }
    }
}


for _region_markets in MARKETS_BY_REGION.values():
    for _market_config in _region_markets.values():
        if _market_config.get("is_bond_special", False):
            _market_config["curve_verified"] = False
            continue
        _market_config["rate"] = "最新實際值／預期值：請見 Investing.com 即時日曆"
        for _pmi_key in ("mfg_pmi", "svc_pmi"):
            _market_config[_pmi_key] = "最新實際值／預期值：請見 Investing.com 即時日曆"
        _market_config["ppi"] = "最新實際值／預期值：請見 Investing.com 即時日曆"
        _market_config["core_cpi"] = "最新實際值／預期值：請見 Investing.com 即時日曆"


def _find_market_config(markets: dict, market_name: str) -> dict | None:
    for region_markets in markets.values():
        if market_name in region_markets:
            return region_markets[market_name]
    return None


def _point_row(label: str, point: dict) -> dict:
    return {
        "指標": label,
        "最新值": point.get("value", "曲線資料"),
        "資料期": point.get("period", "—"),
        "性質": point.get("kind", "—"),
        "來源": point.get("source_name", "—"),
        "來源網址": point.get("source", "—"),
        "狀態": "✅ 已通過格式與範圍檢查",
    }


def _series_xy(series: dict, max_points: int = 12) -> tuple[list[str], list[float]]:
    """Sort annual/monthly series chronologically and keep the newest points."""
    pairs = _extract_series_pairs(series)
    if not pairs:
        pairs = [(str(period), float(value)) for period, value in series.items() if _valid_number(value, -1e15, 1e15) is not None]
        pairs = sorted(pairs, key=lambda item: item[0])
    pairs = pairs[-max_points:]
    return [period for period, _ in pairs], [value for _, value in pairs]


def apply_global_market_data(markets: dict, sync_result: dict) -> None:
    labels = {
        "gdp_yoy": "實質 GDP 年增率（實際）",
        "cpi_yoy": "CPI 年增率（實際）",
        "mfg_pmi": "製造業 PMI",
        "svc_pmi": "服務業 PMI",
        "policy_rate": "政策利率",
        "imf_gdp_growth": "IMF 全年實質 GDP 成長",
        "imf_cpi": "IMF 全年 CPI",
        "imf_savings": "IMF 總儲蓄率／GDP",
        "imf_investment": "IMF 總投資率／GDP",
        "imf_export_growth": "IMF 商品與服務出口量成長",
        "imf_import_growth": "IMF 商品與服務進口量成長",
        "ppi": "生產者物價指數（PPI）年增率",
        "core_cpi": "核心 CPI 年增率",
    }
    for market_name, result in sync_result.get("markets", {}).items():
        config = _find_market_config(markets, market_name)
        if config is None:
            continue
        points = result.get("points", {})
        gdp_actual, gdp_imf = points.get("gdp_yoy"), points.get("imf_gdp_growth")
        if gdp_actual or gdp_imf:
            actual_text = (
                f"實際：{gdp_actual['value']:.2f}% ({gdp_actual['period']})"
                if gdp_actual else "最新公布值／預期值：請見 Investing.com 日曆"
            )
            imf_text = (
                f"IMF {gdp_imf['period']}：{gdp_imf['value']:.2f}%"
                if gdp_imf else "IMF：暫時無資料"
            )
            config["gdp"] = f"{actual_text} | {imf_text}"

        cpi_actual, cpi_imf = points.get("cpi_yoy"), points.get("imf_cpi")
        if cpi_actual or cpi_imf:
            actual_text = (
                f"實際：{cpi_actual['value']:.2f}% ({cpi_actual['period']})"
                if cpi_actual else "最新公布值／預期值：請見 Investing.com 日曆"
            )
            imf_text = (
                f"IMF {cpi_imf['period']}：{cpi_imf['value']:.2f}%"
                if cpi_imf else "IMF：暫時無資料"
            )
            config["cpi"] = f"{actual_text} | {imf_text}"

        for point_key, config_key in (("mfg_pmi", "mfg_pmi"), ("svc_pmi", "svc_pmi")):
            if point_key in points:
                point = points[point_key]
                zone = "擴張" if point["value"] >= 50 else "收縮"
                config[config_key] = f"實際：{point['value']:.1f} ({point['period']}，{zone})"
            else:
                config[config_key] = "最新實際值／預期值：請見 Investing.com 即時日曆"
        for point_key, config_key in (("ppi", "ppi"), ("core_cpi", "core_cpi")):
            if point_key in points:
                point = points[point_key]
                config[config_key] = f"實際：{point['value']:.2f}% ({point['period']})"
            else:
                config[config_key] = "最新實際值／預期值：請見 Investing.com 即時日曆"
        if "policy_rate" in points:
            point = points["policy_rate"]
            config["rate"] = f"實際：{point['value']:.2f}% ({point['period']})"
        else:
            config["rate"] = "最新實際值／預期值：請見 Investing.com 即時日曆"
        if "imf_savings" in points and "macro_savings_countries" in config:
            try:
                country_index = config["macro_savings_countries"].index("中國")
                config["macro_savings_rates"][country_index] = round(points["imf_savings"]["value"], 2)
            except (ValueError, IndexError):
                pass

        config["macro_history"] = {
            "gdp": points.get("imf_gdp_growth", {}).get("series", {}),
            "cpi": points.get("imf_cpi", {}).get("series", {}),
            "savings": points.get("imf_savings", {}).get("series", {}),
            "investment": points.get("imf_investment", {}).get("series", {}),
            "exports": points.get("imf_export_growth", {}).get("series", {}),
            "imports": points.get("imf_import_growth", {}).get("series", {}),
        }
        config["actual_history"] = {
            key: points[key].get("series", {})
            for key in ("gdp_yoy", "cpi_yoy", "mfg_pmi", "svc_pmi", "policy_rate", "ppi", "core_cpi")
            if key in points and points[key].get("series")
        }

        config["data_provenance"] = [
            _point_row(labels.get(key, key), point) for key, point in points.items()
        ]
        config["data_sync_errors"] = result.get("errors", [])
        config["data_fetched_at"] = sync_result.get("fetched_at", "—")
        if points:
            config["update_date"] = sync_result.get("fetched_at", "—").split(" ")[0]


def apply_bond_dynamic_data(markets: dict, sync_result: dict) -> None:
    bond_markets = markets["債券市場 (Fixed Income Markets)"]
    ust = bond_markets["美國公債 (US Treasuries)"]
    em = bond_markets["新興市場債 (Emerging Market Bonds)"]
    hy = bond_markets["非投資等級債 (High Yield Bonds / Junk Bonds)"]
    points = sync_result.get("points", {})
    provenance_by_market = {"UST": [], "EM": [], "HY": []}

    curve_point = points.get("treasury_curve")
    if curve_point:
        curve_values = [curve_point["curve"].get(maturity) for maturity in ust["curve_x"]]
        if all(value is not None for value in curve_values):
            ust["curve_y"] = curve_values
            ust["curve_verified"] = True
            ust["curve_source"] = curve_point.get("source")
            ust["curve_period"] = curve_point.get("period")
            ust["curve_scenarios"]["目前即時曲線 (Current)"] = curve_values
            ust["update_date"] = curve_point["period"]
            two_year = curve_point["curve"].get("2Y")
            ten_year = curve_point["curve"].get("10Y")
            if two_year is not None and ten_year is not None:
                slope_bps = round((ten_year - two_year) * 100)
                ust["bond_desc"] = (
                    f"美國財政部官方殖利率曲線更新至 {curve_point['period']}；"
                    f"2 年期 {two_year:.2f}%、10 年期 {ten_year:.2f}%，10Y-2Y 斜率 {slope_bps:+d} bps。"
                )
        provenance_by_market["UST"].append(_point_row("美國公債殖利率曲線", curve_point))

    debt_point = points.get("us_total_debt")
    if debt_point:
        ust["ust_total_debt"] = f"${debt_point['value'] / 1e12:,.2f} 兆美元"
        ust["ust_total_desc"] = f"美國財政部 Debt to the Penny 官方資料，更新至 {debt_point['period']}。"
        provenance_by_market["UST"].append(_point_row("美國公債總額", debt_point))

    em_point = points.get("em_oas")
    if em_point:
        oas_bps = round(em_point["value"] * 100)
        em["metrics_y"][1] = round(em_point["value"], 2)
        em["metrics_y"][4] = oas_bps
        em["panic_index_val"] = f"{oas_bps} bps (新興市場公司債 OAS)"
        em["update_date"] = em_point["period"]
        em["bond_desc"] = f"FRED 新興市場公司債 OAS 更新至 {em_point['period']}，最新為 {oas_bps} bps。"
        provenance_by_market["EM"].append(_point_row("新興市場公司債 OAS", em_point))

    hy_point = points.get("hy_oas")
    if hy_point:
        oas_bps = round(hy_point["value"] * 100)
        hy["metrics_y"][1] = round(hy_point["value"], 2)
        hy["metrics_y"][4] = oas_bps
        hy["panic_index_val"] = f"{oas_bps} bps (美國高收益債 OAS)"
        hy["update_date"] = hy_point["period"]
        hy["bond_desc"] = f"FRED 美國高收益債 OAS 更新至 {hy_point['period']}，最新為 {oas_bps} bps。"
        provenance_by_market["HY"].append(_point_row("美國高收益債 OAS", hy_point))

    flow_point = points.get("fund_flow_proxy")
    if flow_point:
        target_by_type = {"UST": ust, "HY": hy, "EM": em}
        flow_type = flow_point.get("category")
        target = target_by_type.get(flow_type)
        if target is not None:
            target["fund_flow_proxy"] = flow_point
            provenance_by_market[flow_type].append(_point_row("ETF 免費資金流代理", flow_point))
            for error in flow_point.get("errors", []):
                target.setdefault("data_sync_errors", []).append(f"ETF 資金流部分缺漏：{error}")

    for config, key in ((ust, "UST"), (em, "EM"), (hy, "HY")):
        config["data_provenance"] = provenance_by_market[key]
        config["data_sync_errors"] = config.get("data_sync_errors", []) + sync_result.get("errors", [])
        config["data_fetched_at"] = sync_result.get("fetched_at", "—")


def apply_china_dynamic_data(markets: dict, sync_result: dict) -> None:
    """Overlay verified web values onto the China dashboard configuration."""
    china = markets["東北亞與大中華市場 (Northeast Asia & Greater China)"]["中國 (SSE / 上證指數)"]
    points = sync_result.get("points", {})

    gdp_actual = points.get("gdp_yoy")
    gdp_imf = points.get("imf_gdp_growth")
    if gdp_actual or gdp_imf:
        actual_text = (
            f"實際：{gdp_actual['value']:.2f}% ({gdp_actual['period']})"
            if gdp_actual else "實際：尚無可授權的即時來源"
        )
        forecast_text = (
            f"IMF {gdp_imf['period']}：{gdp_imf['value']:.2f}%"
            if gdp_imf else "IMF：暫時無法取得"
        )
        china["gdp"] = f"{actual_text} | {forecast_text}"

    cpi_actual = points.get("cpi_yoy")
    cpi_imf = points.get("imf_cpi")
    if cpi_actual or cpi_imf:
        actual_text = (
            f"實際：{cpi_actual['value']:.2f}% ({cpi_actual['period']})"
            if cpi_actual else "實際：尚無可授權的即時來源"
        )
        forecast_text = (
            f"IMF {cpi_imf['period']}：{cpi_imf['value']:.2f}%"
            if cpi_imf else "IMF：暫時無法取得"
        )
        china["cpi"] = f"{actual_text} | {forecast_text}"

    if "mfg_pmi" in points:
        point = points["mfg_pmi"]
        zone = "擴張區間" if point["value"] >= 50 else "收縮區間"
        china["mfg_pmi"] = f"實際：{point['value']:.1f} ({point['period']}，{zone})"
    if "svc_pmi" in points:
        point = points["svc_pmi"]
        zone = "擴張區間" if point["value"] >= 50 else "收縮區間"
        china["svc_pmi"] = f"實際：{point['value']:.1f} ({point['period']}，{zone})"

    for point_key, config_key, label in (
        ("ppi", "ppi", "PPI"),
        ("core_cpi", "core_cpi", "核心 CPI"),
    ):
        if point_key in points:
            point = points[point_key]
            china[config_key] = f"實際：{point['value']:.2f}% ({point['period']}，{label})"

    if "china_lpr" in points:
        point = points["china_lpr"]
        china["rate_label"] = "LPR 貸款市場報價利率"
        china["rate"] = (
            f"1年期 {point['one_year']:.2f}%｜5年期以上 {point['five_year']:.2f}% "
            f"({point['period']})"
        )

    if "imf_savings" in points:
        china_index = china["macro_savings_countries"].index("中國")
        china["macro_savings_rates"][china_index] = round(points["imf_savings"]["value"], 2)

    chart_mappings = {
        "china_fai_y": [
            "fai_infrastructure", "fai_manufacturing", "fai_hightech", "fai_realestate"
        ],
        "china_retail_y": [
            "retail_goods", "retail_catering", "retail_tradein", "retail_total"
        ],
        "china_property_y": [
            "property_investment", "property_sales_area", "property_new_starts", "property_inventory"
        ],
        "china_new_quality_y": [
            "new_quality_it", "new_quality_equipment", "new_quality_materials",
            "new_quality_biomed", "new_quality_nev"
        ],
    }
    for config_key, point_keys in chart_mappings.items():
        current_values = list(china[config_key])
        for index, point_key in enumerate(point_keys):
            if point_key in points:
                current_values[index] = round(points[point_key]["value"], 2)
        china[config_key] = current_values

    successful_points = list(points.values())
    if successful_points:
        china["update_date"] = sync_result["fetched_at"].split(" ")[0]

    labels = {
        "gdp_yoy": "中國實質 GDP 年增率",
        "cpi_yoy": "中國 CPI 年增率",
        "mfg_pmi": "中國製造業 PMI",
        "svc_pmi": "中國服務業／非製造業 PMI",
        "ppi": "中國 PPI 年增率",
        "core_cpi": "中國核心 CPI 年增率",
        "imf_gdp_growth": "IMF 中國全年實質 GDP 成長預測",
        "imf_cpi": "IMF 中國全年 CPI 預測",
        "imf_savings": "IMF 中國總儲蓄率／GDP",
        "imf_investment": "IMF 中國總投資率／GDP",
        "imf_current_account": "IMF 中國經常帳／GDP",
        "china_lpr": "中國 LPR（1年期／5年期以上）",
        "fai_infrastructure": "基礎設施投資年增率",
        "fai_manufacturing": "製造業投資年增率",
        "fai_hightech": "高技術產業投資年增率",
        "fai_realestate": "房地產開發投資年增率",
        "retail_goods": "商品零售年增率",
        "retail_catering": "餐飲收入年增率",
        "retail_tradein": "以舊換新相關零售年增率",
        "retail_total": "社會消費品零售總額年增率",
        "property_investment": "房地產開發投資年增率",
        "property_sales_area": "新建商品房銷售面積年增率",
        "property_new_starts": "房屋新開工面積年增率",
        "property_inventory": "商品房待售面積年增率",
        "new_quality_it": "新一代資訊技術指標",
        "new_quality_equipment": "高端裝備製造指標",
        "new_quality_materials": "新材料指標",
        "new_quality_biomed": "生物醫藥指標",
        "new_quality_nev": "新能源汽車／綠色環保指標",
    }
    china_rows = [
        {
            "指標": labels.get(key, key),
            "最新值": point.get("value"),
            "資料期": point.get("period", "—"),
            "性質": point.get("kind", "—"),
            "來源": point.get("source_name", "—"),
            "來源網址": point.get("source", "—"),
            "狀態": "✅ 已通過範圍檢查",
        }
        for key, point in points.items()
    ]
    existing_rows = china.get("data_provenance", [])
    seen = {(row.get("指標"), row.get("資料期"), row.get("來源")) for row in existing_rows}
    china["data_provenance"] = existing_rows + [
        row for row in china_rows
        if (row.get("指標"), row.get("資料期"), row.get("來源")) not in seen
    ]
    china["data_sync_errors"] = china.get("data_sync_errors", []) + sync_result.get("errors", [])
    china["data_fetched_at"] = sync_result.get("fetched_at", "—")


with st.sidebar:
    st.subheader("🔄 網站資料同步")
    st.caption("13 個市場的 IMF 指標每 6 小時整批核對；Investing.com 日曆會依所選國家即時切換。")
    if st.button("立即重新抓取網站資料", use_container_width=True):
        st.cache_data.clear()
        st.rerun()
    show_reference_charts = st.toggle("顯示非網站同步的情境參考圖", value=False)
    with st.expander("資料來源說明", expanded=False):
        st.markdown(
            "- GDP、CPI、儲蓄率、投資率：IMF DataMapper 官方 API\n"
            "- 各國最新實際值、預期值、前值與發布時間：Investing.com 官方經濟日曆元件\n"
            "- 美國公債與信用利差：美國財政部與 FRED"
        )
        st.markdown("[IMF DataMapper](https://www.imf.org/external/datamapper/datasets/WEO)｜[Investing.com 經濟日曆](https://www.investing.com/economic-calendar/)")

col_title, col_btn = st.columns([3, 1], vertical_alignment="center")
with col_title:
    st.title("🌐 全球重點市場、總經、融資與期現貨儀表板")
with col_btn:
    generate_report = st.button("🚀 一鍵產生所有市場報告", use_container_width=True)

col_region, col_market = st.columns(2)
with col_region:
    selected_region = st.selectbox("1. 選擇市場區域：", list(MARKETS_BY_REGION.keys()))
with col_market:
    selected_market = st.selectbox("2. 選擇該區域下的標的：", list(MARKETS_BY_REGION[selected_region].keys()))

with st.spinner("正在核對 13 個市場的 IMF 指標；首次載入可能需要數秒……"):
    GLOBAL_MARKET_SYNC = load_global_market_data()
    apply_global_market_data(MARKETS_BY_REGION, GLOBAL_MARKET_SYNC)

selected_static = MARKETS_BY_REGION[selected_region][selected_market]
if selected_static.get("is_bond_special", False):
    with st.spinner("正在同步官方債券資料……"):
        BOND_DATA_SYNC = load_bond_dynamic_data(selected_static.get("bond_type", "UST"))
        apply_bond_dynamic_data(MARKETS_BY_REGION, BOND_DATA_SYNC)
if selected_static.get("is_china_special", False):
    with st.spinner("正在同步中國 LPR 與 IMF 指標……"):
        CHINA_DATA_SYNC = load_china_dynamic_data()
        apply_china_dynamic_data(MARKETS_BY_REGION, CHINA_DATA_SYNC)

config = MARKETS_BY_REGION[selected_region][selected_market]
score = config['score']
market_fundamentals = None
if not config.get("is_bond_special", False):
    fundamental_ticker = MARKET_FUNDAMENTAL_TICKERS.get(selected_market)
    if fundamental_ticker:
        try:
            market_fundamentals = fetch_market_fundamentals(fundamental_ticker)
            config["market_fundamentals"] = market_fundamentals
        except Exception as exc:
            config.setdefault("data_sync_errors", []).append(f"市場估值：{exc}")

if generate_report:
    st.success("🎉 所有市場總經、融資與期現貨分析報告已成功封裝為 Word 檔！")
    docx_file = generate_word_report(MARKETS_BY_REGION)
    st.download_button(
        label="📥 點擊直接下載 Word 綜合分析報告 (.docx)",
        data=docx_file,
        file_name="Global_Markets_Margin_Futures_Report.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        use_container_width=True
    )
    st.markdown("---")

st.subheader("🌐 全球所有國家與區域市場總覽總表")
st.caption("📌 IMF 年度欄位已逐國核對；各國政策利率、PMI 與最新公布值請以頁面中的 Investing.com 即時日曆為準。")

summary_data = []
for region_name, markets in MARKETS_BY_REGION.items():
    for market_name, m_info in markets.items():
        summary_data.append({
            "市場區域": region_name.split("(")[0].strip(),
            "市場標的": market_name,
            "Ticker": m_info['ticker'],
            "預估 P/E": (
                m_info.get("market_fundamentals", {}).get("forward_pe")
                or ("選取市場後載入" if not m_info.get("is_bond_special", False) else "N/A")
            ),
            "情緒/壓力分": m_info['score'],
            "更新日期": m_info['update_date'],
            "CPI 通膨": m_info['cpi'].split("|")[0].replace("實際：", "").strip(),
            "利率／LPR": m_info['rate'].split("|")[0].replace("實際：", "").strip(),
            "已驗證來源數": len(m_info.get("data_provenance", [])),
            "同步警示數": len(m_info.get("data_sync_errors", [])),
        })

df_summary = pd.DataFrame(summary_data)
st.dataframe(df_summary, use_container_width=True, hide_index=True)
st.markdown("---")

live_val, live_chg, live_status = fetch_live_market_data(config['ticker'])
market_history = None
if not config.get("is_bond_special", False):
    try:
        market_history = fetch_market_history(config['ticker'])
    except Exception as exc:
        config.setdefault("data_sync_errors", []).append(f"市場價格歷史：{exc}")

st.markdown("---")

c_live1, c_live2, c_live3 = st.columns(3)
with c_live1:
    st.metric(label=f"[{selected_market}] 即時指標價格", value=f"{live_val}" if live_val else "資料載入中", delta=f"{live_chg}%" if live_chg else None)
with c_live2:
    st.info(f"**數據來源狀態**：{live_status} (Ticker: `{config['ticker']}`)")
with c_live3:
    st.success(f"**市場恐慌與壓力指數**：{score} 分 (區間 -10 ~ +10)")

st.markdown("---")

if not config.get("is_bond_special", False):
    st.subheader(f"📊 [{selected_market}] 總體經濟基本面、PMI 與市場恐慌指標")
    st.caption(f"📌 **本區塊數據最後更新日期**：`{config['update_date']}`")

    c_macro1, c_macro2, c_macro3, c_macro4 = st.columns(4)
    with c_macro1:
        st.info(f"**GDP 表現**\n\n{config['gdp']}")
    with c_macro2:
        st.success(f"**CPI 通膨率**\n\n{config['cpi']}")
    with c_macro3:
        st.warning(f"**{config.get('rate_label', '政策利率')}**\n\n{config['rate']}")
    with c_macro4:
        st.error(f"**恐慌指數 ({config['panic_index_name']})**\n\n{config['panic_index_val']}")

    c_pmi1, c_pmi2, c_ppi, c_core_cpi = st.columns(4)
    with c_pmi1:
        st.info(f"**🏭 製造／工業 PMI**\n\n{config['mfg_pmi']}")
    with c_pmi2:
        st.info(f"**🏢 服務業 PMI**\n\n{config['svc_pmi']}")
    with c_ppi:
        st.warning(f"**🏗️ PPI 生產者物價**\n\n{config['ppi']}")
    with c_core_cpi:
        st.success(f"**🧺 核心 CPI**\n\n{config['core_cpi']}")
    st.caption(f"⚠️ 市場情緒與壓力：{config['panic_index_desc']}")

    with st.expander("🔎 查看自動更新來源、資料期與同步狀態", expanded=False):
        st.caption(f"最近擷取：{config.get('data_fetched_at', '—')}")
        if config.get("data_provenance"):
            st.dataframe(pd.DataFrame(config["data_provenance"]), use_container_width=True, hide_index=True)
        else:
            st.warning("目前沒有網站資料通過驗證，畫面使用內建備援值。")
        for error in config.get("data_sync_errors", []):
            st.write(f"• {error}")

    investing_country_code = INVESTING_COUNTRY_CODES.get(selected_market)
    if investing_country_code:
        st.markdown("---")
        st.subheader(f"🗓️ [{selected_market}] Investing.com 即時經濟日曆")
        st.caption("官方元件會隨所選國家切換；可在日曆中查看服務業 PMI、製造／工業 PMI、PPI、核心 CPI 的 Actual、Forecast、Previous 與發布時間。")
        investing_widget_url = (
            "https://sslecal2.investing.com?"
            "columns=exc_flags,exc_currency,exc_importance,exc_actual,exc_forecast,exc_previous"
            "&features=datepicker,timezone"
            f"&countries={investing_country_code}&calType=week&timeZone=8&lang=1"
        )
        components.iframe(investing_widget_url, height=520, scrolling=True)
        st.markdown("[若日曆元件被瀏覽器阻擋，請直接開啟 Investing.com 經濟日曆](https://www.investing.com/economic-calendar/)")

    macro_history = config.get("macro_history", {})
    if any(macro_history.values()) or market_history:
        st.markdown("---")
        st.subheader(f"📈 [{selected_market}] 自動更新趨勢圖")
        st.caption("圖表直接使用本次同步的 IMF 完整年度序列與市場收盤價；來源更新後，快取到期或按下重新抓取即會重畫。")
        dynamic_cols = st.columns(2)
        with dynamic_cols[0]:
            fig_macro = go.Figure()
            for key, label, color in (
                ("gdp", "實質 GDP 成長率", "#1f77b4"),
                ("cpi", "CPI 通膨率", "#d62728"),
            ):
                x_values, y_values = _series_xy(macro_history.get(key, {}))
                if x_values:
                    fig_macro.add_trace(go.Scatter(
                        x=x_values, y=y_values, mode="lines+markers", name=label,
                        line=dict(width=3, color=color),
                    ))
            fig_macro.update_layout(
                title="IMF 年度 GDP 與 CPI（含估計／預測）", template="plotly_white",
                height=330, margin=dict(l=10, r=10, t=45, b=10),
                yaxis_title="年增率 (%)", hovermode="x unified",
            )
            if fig_macro.data:
                st.plotly_chart(fig_macro, use_container_width=True)
            else:
                st.warning("GDP／CPI 歷史序列尚未取得；請查看上方同步狀態。")

        with dynamic_cols[1]:
            fig_balance = go.Figure()
            for key, label, color in (
                ("savings", "總儲蓄率", "#2ca02c"),
                ("investment", "總投資率", "#ff7f0e"),
            ):
                x_values, y_values = _series_xy(macro_history.get(key, {}))
                if x_values:
                    fig_balance.add_trace(go.Scatter(
                        x=x_values, y=y_values, mode="lines+markers", name=label,
                        line=dict(width=3, color=color),
                    ))
            fig_balance.update_layout(
                title="IMF 儲蓄率與投資率", template="plotly_white",
                height=330, margin=dict(l=10, r=10, t=45, b=10),
                yaxis_title="占 GDP 比率 (%)", hovermode="x unified",
            )
            if fig_balance.data:
                st.plotly_chart(fig_balance, use_container_width=True)
            else:
                st.warning("儲蓄率／投資率歷史序列尚未取得；請查看上方同步狀態。")

        actual_history = config.get("actual_history", {})
        if any(actual_history.values()):
            actual_cols = st.columns(2)
            with actual_cols[0]:
                fig_actual = go.Figure()
                for key, label in (
                    ("gdp_yoy", "GDP 年增率"), ("cpi_yoy", "CPI 年增率"),
                    ("core_cpi", "核心 CPI 年增率"), ("ppi", "PPI 年增率"),
                    ("policy_rate", "政策利率"),
                ):
                    x_values, y_values = _series_xy(actual_history.get(key, {}), max_points=36)
                    if x_values:
                        fig_actual.add_trace(go.Scatter(x=x_values, y=y_values, mode="lines+markers", name=label))
                fig_actual.update_layout(
                    title="月／季實際值歷史", template="plotly_white", height=320,
                    margin=dict(l=10, r=10, t=45, b=10), yaxis_title="百分比 (%)", hovermode="x unified",
                )
                if fig_actual.data:
                    st.plotly_chart(fig_actual, use_container_width=True)
                else:
                    st.info("最新公布值請參考上方 Investing.com 即時日曆。")
            with actual_cols[1]:
                fig_pmi_history = go.Figure()
                for key, label in (("mfg_pmi", "製造業 PMI"), ("svc_pmi", "服務業 PMI")):
                    x_values, y_values = _series_xy(actual_history.get(key, {}), max_points=36)
                    if x_values:
                        fig_pmi_history.add_trace(go.Scatter(x=x_values, y=y_values, mode="lines+markers", name=label))
                if fig_pmi_history.data:
                    fig_pmi_history.add_hline(y=50, line_dash="dash", line_color="#7f7f7f", annotation_text="榮枯線")
                    fig_pmi_history.update_layout(
                        title="PMI 實際值歷史", template="plotly_white", height=320,
                        margin=dict(l=10, r=10, t=45, b=10), yaxis_title="指數", hovermode="x unified",
                    )
                    st.plotly_chart(fig_pmi_history, use_container_width=True)
                else:
                    st.info("最新 PMI 請參考上方 Investing.com 即時日曆。")

        if market_history:
            fig_price = go.Figure(go.Scatter(
                x=market_history["dates"], y=market_history["values"],
                mode="lines", name=config["ticker"], line=dict(color="#6f42c1", width=2),
            ))
            fig_price.update_layout(
                title=f"{selected_market} 近一年調整後收盤價", template="plotly_white",
                height=330, margin=dict(l=10, r=10, t=45, b=10),
                yaxis_title="價格", hovermode="x unified",
            )
            st.plotly_chart(fig_price, use_container_width=True)
            st.caption(f"市場行情來源：{market_history['source_name']}；資料期：{market_history['period']}。")

    st.markdown("---")
    st.subheader(f"📊 [{selected_market}] 自動更新估值、企業獲利預估與進出口")
    st.caption("進出口採 IMF 商品與服務量年增率；估值採代表性市場 ETF。來源更新後，快取到期或按下側欄重新抓取即會重畫。")

    export_x, export_y = _series_xy(macro_history.get("exports", {}), max_points=10)
    import_x, import_y = _series_xy(macro_history.get("imports", {}), max_points=10)
    fig_trade_dynamic = go.Figure()
    if export_x:
        fig_trade_dynamic.add_trace(go.Scatter(
            x=export_x, y=export_y, mode="lines+markers", name="出口量年增率",
            line=dict(color="#2ca02c", width=3),
        ))
    if import_x:
        fig_trade_dynamic.add_trace(go.Scatter(
            x=import_x, y=import_y, mode="lines+markers", name="進口量年增率",
            line=dict(color="#d62728", width=3),
        ))
    fig_trade_dynamic.add_hline(y=0, line_dash="dash", line_color="#7f7f7f")
    fig_trade_dynamic.update_layout(
        title="IMF 商品與服務進出口量成長（含估計／預測）",
        template="plotly_white", height=350, margin=dict(l=10, r=10, t=45, b=10),
        yaxis_title="年增率 (%)", hovermode="x unified",
    )
    if fig_trade_dynamic.data:
        st.plotly_chart(fig_trade_dynamic, use_container_width=True)
    else:
        st.warning("IMF 進出口序列暫時未取得；程式不會以內建數字替代。")

    valuation_cols = st.columns(2)
    with valuation_cols[0]:
        st.markdown("##### 市場本益比")
        if market_fundamentals:
            pe_labels, pe_values = [], []
            if market_fundamentals.get("trailing_pe") is not None:
                pe_labels.append("追蹤 P/E")
                pe_values.append(market_fundamentals["trailing_pe"])
            if market_fundamentals.get("forward_pe") is not None:
                pe_labels.append("預估 P/E")
                pe_values.append(market_fundamentals["forward_pe"])
            fig_pe_dynamic = go.Figure(go.Bar(
                x=pe_labels, y=pe_values, text=[f"{value:.2f}x" for value in pe_values],
                textposition="auto", marker_color=["#7f7f7f", "#ff7f0e"][:len(pe_values)],
            ))
            fig_pe_dynamic.update_layout(
                template="plotly_white", height=320, margin=dict(l=10, r=10, t=20, b=10),
                yaxis_title="倍數 (x)",
            )
            st.plotly_chart(fig_pe_dynamic, use_container_width=True)
        else:
            st.warning("本益比來源暫時無資料；未使用舊數字補值。")

    with valuation_cols[1]:
        st.markdown("##### 企業獲利預估（EPS 指數）")
        if market_fundamentals and market_fundamentals.get("forward_eps_index") is not None:
            eps_values = [market_fundamentals["eps_base_index"], market_fundamentals["forward_eps_index"]]
            fig_eps_dynamic = go.Figure(go.Bar(
                x=["追蹤 EPS 基準", "預估 EPS"], y=eps_values,
                text=[f"{value:.1f}" for value in eps_values], textposition="auto",
                marker_color=["#1f77b4", "#9467bd"],
            ))
            fig_eps_dynamic.update_layout(
                template="plotly_white", height=320, margin=dict(l=10, r=10, t=20, b=10),
                yaxis_title="指數（追蹤 EPS＝100）",
            )
            st.plotly_chart(fig_eps_dynamic, use_container_width=True)
            growth = market_fundamentals.get("implied_eps_growth")
            st.metric("隱含企業 EPS 成長率", f"{growth:+.2f}%" if growth is not None else "暫無資料")
        else:
            st.warning("企業獲利預估暫時無足夠資料；未使用內建情境值。")

    if market_fundamentals:
        st.caption(
            f"估值代理：{market_fundamentals['source_name']}；擷取時間：{market_fundamentals['period']}。"
            f"企業獲利算法：{market_fundamentals['growth_method']}；這是市場代理估計，不是單一公司的財報預測。"
        )

    if show_reference_charts and "trade_quarters" in config and len(config["trade_quarters"]) > 0:
        st.markdown("---")
        with st.expander(f"📐 [{selected_market}] 內建情境圖（非網站自動更新）", expanded=False):
            st.warning("以下進出口、企業獲利與本益比為原始模型情境，不代表本次網站最新值；決策請以上方自動更新圖及來源表為準。")
        
            col_chart1, col_chart2 = st.columns(2)
        
            with col_chart1:
                st.markdown("##### 🌐 各季度進出口金額走勢圖")
                fig_trade = go.Figure()
                fig_trade.add_trace(go.Bar(
                    x=config["trade_quarters"], y=config["export_data"],
                    name="出口額 (Export)", marker_color="#2ca02c"
                ))
                fig_trade.add_trace(go.Bar(
                    x=config["trade_quarters"], y=config["import_data"],
                    name="進口額 (Import)", marker_color="#d62728"
                ))
                fig_trade.update_layout(
                    barmode='group', template="plotly_white", height=320,
                    margin=dict(l=10, r=10, t=30, b=10),
                    yaxis=dict(title="金額 (億美元)"),
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
                )
                st.plotly_chart(fig_trade, use_container_width=True)

            with col_chart2:
                st.markdown("##### 📊 本益比 (P/E) 與預估企業獲利走勢圖")
                fig_pe_earn = make_subplots(specs=[[{"secondary_y": True}]])
                fig_pe_earn.add_trace(go.Bar(
                    x=config["earnings_labels"], y=config["earnings_history"],
                    name="企業獲利/純益", marker_color="#1f77b4", opacity=0.7
                ), secondary_y=False)
                fig_pe_earn.add_trace(go.Scatter(
                    x=config["pe_labels"], y=config["pe_history"], name="本益比 (P/E)",
                    mode="lines+markers", line=dict(color="#ff7f0e", width=3)
                ), secondary_y=True)
                fig_pe_earn.update_layout(
                    template="plotly_white", height=320,
                    margin=dict(l=10, r=10, t=30, b=10),
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
                )
                st.plotly_chart(fig_pe_earn, use_container_width=True)

if config.get("is_taiwan_special", False) and show_reference_charts:
    st.markdown("---")
    st.subheader("🇹🇼 台灣市場專屬深度追蹤：外資期現貨動向、融資餘額變化與估值趨勢")
    
    col_tw1, col_tw2 = st.columns(2)
    with col_tw1:
        st.markdown("##### 📊 台灣外資期貨與現貨動向對比圖")
        fig_tw_f = go.Figure(go.Bar(
            x=config['tw_futures_x'],
            y=config['tw_futures_y'],
            text=config['tw_futures_y'],
            textposition='auto',
            marker_color=['#2ca02c', '#d62728', '#1f77b4', '#7f7f7f']
        ))
        fig_tw_f.update_layout(
            title="外資與三大法人期現貨多空水位",
            template="plotly_white",
            height=280,
            margin=dict(l=10, r=10, t=30, b=10),
            yaxis=dict(title="金額(億) / 口數(百口)")
        )
        st.plotly_chart(fig_tw_f, use_container_width=True)
        st.caption("💡 **期現貨解析**：同步呈現外資現貨買賣超與台指期未平倉口數（百口為單位），掌握期現貨聯動與避險動向。")

    with col_tw2:
        st.markdown("##### 📈 台灣股市融資餘額近期變化趨勢圖")
        fig_tw_m = go.Figure(go.Scatter(
            x=config['tw_margin_x'],
            y=config['tw_margin_y'],
            mode='lines+markers+text',
            text=[f"{v}億" for v in config['tw_margin_y']],
            textposition='top center',
            line=dict(color='#ff7f0e', width=3),
            marker=dict(size=8)
        ))
        fig_tw_m.update_layout(
            title="上市融資餘額水位變化 (億新台幣)",
            template="plotly_white",
            height=280,
            margin=dict(l=10, r=10, t=30, b=10),
            yaxis=dict(title="融資餘額 (億元)")
        )
        st.plotly_chart(fig_tw_m, use_container_width=True)
        st.caption("💡 **融資解析**：追蹤散戶融資槓桿增減，反映市場融資維持率與散戶追價企圖心。")

if config.get("is_japan_special", False) and show_reference_charts:
    st.markdown("---")
    st.subheader("🇯🇵 日本市場專屬：匯率防線、FIMA Repo 機制與估值/獲利綜合分析儀表板")
    
    fig_jp_quad = make_subplots(
        rows=2, cols=2,
        subplot_titles=(
            "日圓兌美元匯率走勢與防線", 
            "FIMA Repo 機制協助穩定匯率與美債架構", 
            "日本上市企業歷年與預估純益", 
            "日本市場預估本益比 (P/E) 走勢"
        )
    )

    fig_jp_quad.add_trace(
        go.Scatter(x=config['jpy_trend_days'], y=config['jpy_trend_rate'], mode='lines+markers', name='USD/JPY 走勢', line=dict(color='#d62728', width=2.5)),
        row=1, col=1
    )
    fig_jp_quad.add_hline(y=163.8, line_dash="dash", line_color="orange", annotation_text="163-164 極限防線", row=1, col=1)

    fig_jp_quad.add_trace(
        go.Bar(x=config['fima_steps'], y=config['fima_vals'], marker_color=['#1f77b4', '#ff7f0e', '#2ca02c', '#9467bd'], name='FIMA機制強度'),
        row=1, col=2
    )

    fig_jp_quad.add_trace(
        go.Bar(x=config['earnings_labels'], y=config['earnings_history'], marker_color='#2ca02c', opacity=0.8, name='企業總純益(兆日圓)'),
        row=2, col=1
    )

    fig_jp_quad.add_trace(
        go.Scatter(x=config['pe_labels'], y=config['pe_history'], mode='lines+markers', name='預估 P/E', line=dict(color='#1f77b4', width=2.5), marker=dict(symbol='square')),
        row=2, col=2
    )

    fig_jp_quad.update_layout(
        template="plotly_white",
        height=600,
        showlegend=False,
        margin=dict(l=20, r=20, t=40, b=20)
    )

    st.plotly_chart(fig_jp_quad, use_container_width=True)
    st.caption("💡 **日本總合儀表板解析**：結合匯率干預防線、FIMA Repo 流動性機制、春鬥結構性加薪帶動的企業純益成長，以及東證改革帶動的本益比評價優化。")

if config.get("is_korea_special", False) and show_reference_charts:
    st.markdown("---")
    st.subheader("🇰🇷 韓國市場專屬：信用融資餘額與槓桿資金水位追蹤")
    
    col_kr1, col_kr2 = st.columns(2)
    with col_kr1:
        st.markdown("##### 📈 韓國市場信用融資餘額趨勢圖")
        fig_kr_m = go.Figure(go.Scatter(
            x=config['kr_margin_x'],
            y=config['kr_margin_y'],
            mode='lines+markers+text',
            text=[f"{v}兆" for v in config['kr_margin_y']],
            textposition='top center',
            line=dict(color='#d62728', width=3),
            marker=dict(size=8)
        ))
        fig_kr_m.update_layout(
            title="韓國股市信用融資餘額 (兆韓元)",
            template="plotly_white",
            height=280,
            margin=dict(l=10, r=10, t=30, b=10),
            yaxis=dict(title="融資餘額 (兆韓元)")
        )
        st.plotly_chart(fig_kr_m, use_container_width=True)
        st.caption("💡 **融資解析**：韓國散戶與機構透過信用融資與槓桿 ETF 參與科技股行情，融資水位變動是市場多空反轉的重要警訊。")
    with col_kr2:
        st.info("💡 **韓國市場槓桿觀察**：\n\n韓國市場常伴隨高比例的融資與衍生性商品槓桿。當記憶體晶片與半導體供應鏈波動時，信用融資餘額的快速增減往往會加劇市場的短線多空震盪（如融資斷頭或軋空手）。")

if config.get("is_china_special", False):
    st.markdown("---")
    st.subheader("🇨🇳 中國總經三大支柱與特色深度視覺化：固定資產、內需、房市、儲蓄率與新質生產力")

    st.markdown("##### 🔎 網站資料來源與正確性檢查")
    st.caption(f"最近一次擷取：{config.get('data_fetched_at', '—')}；成功資料會顯示資料期、性質與來源，未成功時不覆蓋原值。")
    provenance = config.get("data_provenance", [])
    if provenance:
        st.dataframe(pd.DataFrame(provenance), use_container_width=True, hide_index=True)
    else:
        st.warning("目前沒有網站資料通過驗證，畫面仍使用內建備援值；請查看下方同步訊息。")

    sync_errors = config.get("data_sync_errors", [])
    if sync_errors:
        with st.expander("⚠️ 部分來源未同步（不會用錯誤值覆蓋）", expanded=False):
            for error in sync_errors:
                st.write(f"• {error}")

    st.warning("下方中國新質生產力結構圖屬於上傳 Excel 的研究參考值，不是 IMF／Investing.com 即時序列；即時 GDP、CPI、PMI 與利率請以上方網站資料區為準。")
    
    col_cn1, col_cn2 = st.columns(2)
    with col_cn1:
        st.markdown("##### 🏗️ 固定資產投資結構表現 (年增率 %)")
        fig_fai = go.Figure(go.Bar(
            x=config['china_fai_x'],
            y=config['china_fai_y'],
            text=[f"{v}%" for v in config['china_fai_y']],
            textposition='auto',
            marker_color=['#1f77b4', '#2ca02c', '#1f77b4', '#d62728']
        ))
        fig_fai.update_layout(
            title="固定資產投資各領域增速 (基建/製造/高技術/房產)",
            template="plotly_white",
            height=280,
            margin=dict(l=10, r=10, t=30, b=10),
            yaxis=dict(title="年增率 (%)")
        )
        st.plotly_chart(fig_fai, use_container_width=True)
        st.caption("💡 **固定資產解析**：基建與高技術產業投資維持韌性，但房地產開發投資持續大幅年減，形成結構分化。")

    with col_cn2:
        st.markdown("##### 🛍️ 內需消費恢復與「以舊換新」動能 (年增率 %)")
        fig_retail = go.Figure(go.Bar(
            x=config['china_retail_x'],
            y=config['china_retail_y'],
            text=[f"{v}%" for v in config['china_retail_y']],
            textposition='auto',
            marker_color=['#ff7f0e', '#2ca02c', '#1f77b4', '#7f7f7f']
        ))
        fig_retail.update_layout(
            title="社會消費品與零售細項增長",
            template="plotly_white",
            height=280,
            margin=dict(l=10, r=10, t=30, b=10),
            yaxis=dict(title="年增率 (%)")
        )
        st.plotly_chart(fig_retail, use_container_width=True)
        st.caption("💡 **內需恢復解析**：餐飲服務零售表現相對較強，社會零售總額增速受總體信心與政策效應遞減影響放緩。")

    st.markdown("##### 🏠 房地產市場指標走勢（投資、銷售與庫存變化）")
    fig_prop = go.Figure(go.Bar(
        x=config['china_property_x'],
        y=config['china_property_y'],
        text=[f"{v}%" for v in config['china_property_y']],
        textposition='auto',
        marker_color=['#d62728', '#d62728', '#d62728', '#ff7f0e']
    ))
    fig_prop.update_layout(
        title="房地產開發投資、銷售面積與待售庫存變動",
        template="plotly_white",
        height=280,
        margin=dict(l=10, r=10, t=30, b=10),
        yaxis=dict(title="年增率 / 變動率 (%)")
    )
    st.plotly_chart(fig_prop, use_container_width=True)
    st.caption("💡 **房市解析**：新房銷售與新開工面積持續探底修正，庫存待售面積呈現增加，市場正透過「以價換量」與政策支持緩慢築底。")

    st.markdown("---")
    st.subheader("💰 台灣、日本、韓國與中國儲蓄率比較 及 🚀 中國「新質生產力」發展圖解")
    
    col_sav1, col_sav2 = st.columns(2)
    with col_sav1:
        st.markdown("##### 📊 台灣、日本、韓國與中國總體儲蓄率比較")
        fig_savings = go.Figure(go.Bar(
            x=config['macro_savings_countries'],
            y=config['macro_savings_rates'],
            text=[f"{v}%" for v in config['macro_savings_rates']],
            textposition='auto',
            marker_color=['#1f77b4', '#ff7f0e', '#2ca02c', '#d62728']
        ))
        fig_savings.update_layout(
            title="四國/地區總體儲蓄率佔 GDP 比例參考",
            template="plotly_white",
            height=300,
            margin=dict(l=10, r=10, t=30, b=10),
            yaxis=dict(title="儲蓄率 (%)")
        )
        st.plotly_chart(fig_savings, use_container_width=True)
        st.caption("💡 **儲蓄率解析**：東亞經濟體普遍具備高儲蓄特性，其中中國儲蓄率長期居高不下，並搭配高投資率推進產業轉型。")

    with col_sav2:
        st.markdown("##### ⚡ 中國「新質生產力」重點領域驅動佔比")
        fig_nq = go.Figure(go.Bar(
            x=config['china_new_quality_x'],
            y=config['china_new_quality_y'],
            text=[f"{v}%" for v in config['china_new_quality_y']],
            textposition='auto',
            marker_color=['#2ca02c', '#1f77b4', '#9467bd', '#ff7f0e', '#e377c2']
        ))
        fig_nq.update_layout(
            title="新質生產力核心戰略產業發展分佈",
            template="plotly_white",
            height=300,
            margin=dict(l=10, r=10, t=30, b=10),
            yaxis=dict(title="發展指數 / 投資增速 (%)")
        )
        st.plotly_chart(fig_nq, use_container_width=True)
        st.caption("💡 **新質生產力解析**：以綠色發展、新能源車、高端裝備與數位訊息技術為核心，擺脫傳統經濟增長路徑。")

if config.get("is_bond_special", False):
    st.markdown("---")
    st.subheader(f"📈 [{selected_market}] 債市深度指標：短長天期殖利率曲線、信用利差、違約風險與部位資金流向")

    with st.expander("🔎 查看債券自動更新來源、資料期與同步狀態", expanded=False):
        st.caption(f"最近擷取：{config.get('data_fetched_at', '—')}")
        if config.get("data_provenance"):
            st.dataframe(pd.DataFrame(config["data_provenance"]), use_container_width=True, hide_index=True)
        else:
            st.warning("目前沒有官方債券資料通過驗證，畫面使用內建備援值。")
        for error in config.get("data_sync_errors", []):
            st.write(f"• {error}")
    
    col_b1, col_b2 = st.columns(2)
    with col_b1:
        st.markdown(f"##### 📉 殖利率曲線結構 (Yield Curve)")
        if config.get("curve_verified", False):
            fig_curve = go.Figure()
            fig_curve.add_trace(go.Scatter(
                x=config['curve_x'], y=config['curve_y'],
                mode='lines+markers+text', text=[str(v) + "%" for v in config['curve_y']], textposition='top center',
                line=dict(color='#1f77b4', width=3), name='各天期殖利率'
            ))
            fig_curve.update_layout(template="plotly_white", height=280, margin=dict(l=10, r=10, t=20, b=10), yaxis=dict(title="殖利率 (%)"))
            st.plotly_chart(fig_curve, use_container_width=True)
            st.caption(
                f"美國財政部官方每日殖利率曲線，資料期：{config.get('curve_period', '—')}。"
                f"來源：{config.get('curve_source', '—')}"
            )
        elif config.get("bond_type") == "UST":
            st.error("美國財政部官方殖利率曲線本次同步失敗，因此不顯示任何內建或舊殖利率；請按側欄重新抓取並查看同步原因。")
        else:
            st.warning("此債券類別沒有免費且一致的官方各天期殖利率曲線，本區不顯示原始內建情境值。")
    with col_b2:
        st.markdown(f"##### 📊 固定收益核心與違約風險指標")
        fig_metrics = go.Figure(go.Bar(
            x=config['metrics_x'], y=config['metrics_y'],
            marker_color=['#1f77b4', '#ff7f0e', '#2ca02c', '#d62728', '#9467bd'],
            text=config['metrics_y'], textposition='auto'
        ))
        fig_metrics.update_layout(template="plotly_white", height=280, margin=dict(l=10, r=10, t=20, b=10), yaxis=dict(title="數值 (年/%/bps)"))
        st.plotly_chart(fig_metrics, use_container_width=True)
        st.caption(config['bond_desc'])

    st.markdown("---")
    st.subheader(f"💵 [{selected_market}] 免費自動更新資金流代理")
    flow_proxy = config.get("fund_flow_proxy")
    if flow_proxy:
        flow_metrics = st.columns(3)
        for column, label, key in (
            (flow_metrics[0], "近 1 日", "flow_1d_mn"),
            (flow_metrics[1], "近 1 週", "flow_1w_mn"),
            (flow_metrics[2], "近 1 月", "flow_1m_mn"),
        ):
            value = flow_proxy.get(key, 0.0)
            with column:
                st.metric(label=f"{label}估算淨流入", value=f"{value:+,.1f} 百萬美元")

        daily_values = flow_proxy.get("daily_flows_mn", [])
        cumulative_values = list(np.cumsum(daily_values))
        flow_colors = ["#2ca02c" if value >= 0 else "#d62728" for value in daily_values]
        fig_fund_flow = go.Figure()
        fig_fund_flow.add_trace(go.Bar(
            x=flow_proxy.get("dates", []), y=daily_values,
            name="每日估算申購／贖回", marker_color=flow_colors,
        ))
        fig_fund_flow.add_trace(go.Scatter(
            x=flow_proxy.get("dates", []), y=cumulative_values,
            name="區間累積資金流", mode="lines", line=dict(color="#1f77b4", width=3),
        ))
        fig_fund_flow.add_hline(y=0, line_dash="dash", line_color="#7f7f7f")
        fig_fund_flow.update_layout(
            title=f"ETF 份額變化推估資金流（{', '.join(flow_proxy.get('tickers', []))}）",
            template="plotly_white", height=360, margin=dict(l=10, r=10, t=45, b=10),
            yaxis_title="百萬美元", hovermode="x unified",
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        )
        st.plotly_chart(fig_fund_flow, use_container_width=True)
        st.caption(
            f"資料更新至 {flow_proxy.get('period', '—')}；來源：{flow_proxy.get('source_name', '—')}。"
            "計算方式為流通份額變化 × 當日收盤價；正值代表 ETF 淨申購、負值代表淨贖回。"
            "這是免費 ETF 代理，不等於整體債券基金市場的 EPFR 資金流，成交量也未被當成資金流。"
        )
    else:
        st.warning("目前免費來源沒有回傳足夠的 ETF 流通份額歷史，因此不顯示推測數字；可在同步狀態查看原因並稍後重抓。")

    # --- 新增的債券資金流向與影響力矩陣 (整合進來) ---
    if show_reference_charts and "bond_flow_data" in config and "cost_impact_data" in config:
        st.markdown("---")
        st.subheader("🌐 全球債券資金流向與市場影響力矩陣")
        col_f1, col_f2 = st.columns(2)
        
        with col_f1:
            st.markdown("##### 📥 各大類債券資金淨流出/入 (億美元)")
            fig_flow = go.Figure(go.Bar(
                x=config["bond_flow_data"]["labels"],
                y=config["bond_flow_data"]["net_flow"],
                marker_color=config["bond_flow_data"]["colors"],
                text=config["bond_flow_data"]["net_flow"],
                textposition='auto'
            ))
            fig_flow.update_layout(template="plotly_white", height=300, margin=dict(l=10, r=10, t=20, b=10))
            st.plotly_chart(fig_flow, use_container_width=True)

        with col_f2:
            st.markdown("##### ⚡ 債券資金成本影響力分數")
            fig_cost = go.Figure(go.Bar(
                x=config["cost_impact_data"]["impact_score"],
                y=config["cost_impact_data"]["labels"],
                orientation='h',
                marker_color='#9467bd',
                text=config["cost_impact_data"]["impact_score"],
                textposition='auto'
            ))
            fig_cost.update_layout(template="plotly_white", height=300, margin=dict(l=10, r=10, t=20, b=10))
            st.plotly_chart(fig_cost, use_container_width=True)

    if show_reference_charts and config.get("bond_type") == "UST" and "curve_scenarios" in config:
        st.markdown("---")
        st.markdown("##### 🌐 美國公債短天期與長天期殖利率曲線動態變動比較圖 (Short & Long Term Yield Curve Scenarios)")
        
        fig_scenarios = go.Figure()
        colors = ['#1f77b4', '#ff7f0e', '#2ca02c', '#d62728']
        
        for idx, (scenario_name, y_vals) in enumerate(config['curve_scenarios'].items()):
            fig_scenarios.add_trace(go.Scatter(
                x=config['curve_x'],
                y=y_vals,
                mode='lines+markers',
                name=scenario_name,
                line=dict(width=3 if idx == 0 else 2, color=colors[idx % len(colors)]),
                marker=dict(size=6)
            ))
            
        fig_scenarios.update_layout(
            title="美債短天期與長天期利率曲線跨時期/情境變動比較",
            template="plotly_white",
            height=340,
            margin=dict(l=10, r=10, t=30, b=10),
            xaxis=dict(title="債券天期 (M = 月, Y = 年)"),
            yaxis=dict(title="殖利率 (%)"),
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
        )
        st.plotly_chart(fig_scenarios, use_container_width=True)
        st.caption("💡 **曲線變動解析**：完整呈現短天期（如 1M-1Y，受聯準會政策利率主導）與長天期（如 10Y-30Y，反映經濟成長與長線通膨預期）之殖利率曲線斜率與位移變遷。")

    if show_reference_charts and config.get("bond_type") == "UST":
        st.markdown("---")
        st.subheader("🇺🇸 美國公債發行總額、各國持有部位與近三個月資金進出動向")
        
        col_t1, col_t2 = st.columns([1, 2])
        with col_t1:
            st.metric(label="🇺🇸 美國公債流通總額 (Total Public Debt)", value=config['ust_total_debt'])
        with col_t2:
            st.info(f"💡 **總額動態解析**：\n\n{config['ust_total_desc']}")
            
        st.markdown("##### 🌐 美債依國家持有部位統計")
        fig_ust_flow = go.Figure(go.Bar(
            x=config['ust_flow_countries'],
            y=config['ust_flow_amounts'],
            text=config['ust_flow_amounts'],
            textposition='auto',
            marker_color=['#1f77b4', '#ff7f0e', '#2ca02c', '#d62728', '#9467bd']
        ))
        fig_ust_flow.update_layout(
            title="主要海外國家持有美國公債總規模 (億美元)",
            template="plotly_white",
            height=300,
            margin=dict(l=10, r=10, t=30, b=10),
            yaxis=dict(title="金額 (億美元)")
        )
        st.plotly_chart(fig_ust_flow, use_container_width=True)
        st.caption(f"📌 **持有解讀**：{config['ust_flow_desc']}")

        st.markdown("---")
        st.markdown("##### 📈 美債依國家近三個月進出資金（持倉變動金額）")
        
        bar_colors = ['#2ca02c' if val >= 0 else '#d62728' for val in config['ust_change_amounts']]
        
        fig_ust_change = go.Figure(go.Bar(
            x=config['ust_change_countries'],
            y=config['ust_change_amounts'],
            text=[f"{val:+.1f}" for val in config['ust_change_amounts']],
            textposition='auto',
            marker_color=bar_colors
        ))
        fig_ust_change.update_layout(
            title="主要國家與地區近三個月美債持倉變動金額 (億美元)",
            template="plotly_white",
            height=300,
            margin=dict(l=10, r=10, t=30, b=10),
            yaxis=dict(title="變動金額 (億美元)")
        )
        st.plotly_chart(fig_ust_change, use_container_width=True)
        st.caption(f"📌 **變動解讀**：{config['ust_change_desc']}")
