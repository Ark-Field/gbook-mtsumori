import io
import os
import urllib.request
from datetime import date

import openpyxl
from openpyxl.cell import MergedCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.pagebreak import Break
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.pdfmetrics import registerFontFamily
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
import requests
import streamlit as st

# ==========================================
# 1. ページ基本設定・定数
# ==========================================
st.set_page_config(page_title="見積書作成システム（APPID: 51）", layout="wide")

APP_ID = 51
DEFAULT_SEARCH_NO = "260920"
DEFAULT_MAX_FETCH = 300
DEFAULT_WINDOW = 5

if "pocket" in st.secrets:
    POCKET_API_KEY = str(st.secrets["pocket"].get("api_key", "")).strip()
    POCKET_BASE_URL = str(
        st.secrets["pocket"].get("base_url", "https://app070.at-pocket.com/arkf05_bb")
    ).strip().rstrip("/")
else:
    token_raw = st.secrets.get("ATPOCKET_API_TOKEN", "")
    if isinstance(token_raw, dict):
        POCKET_API_KEY = str(token_raw.get("api_key", "")).strip()
        POCKET_BASE_URL = str(
            token_raw.get("base_url", "https://app070.at-pocket.com/arkf05_bb")
        ).strip().rstrip("/")
    else:
        POCKET_API_KEY = str(token_raw).strip()
        POCKET_BASE_URL = "https://app070.at-pocket.com/arkf05_bb"

ESTIMATE_NO_FIELD = "field-2"


def clean_val(val) -> str:
    if val is None:
        return ""
    if isinstance(val, dict):
        for key in ("value", "name", "label", "text", "title", "code"):
            if key in val and val.get(key) is not None:
                res = clean_val(val.get(key))
                if res:
                    return res
        return ""
    if isinstance(val, list):
        return ", ".join(clean_val(v) for v in val if clean_val(v))
    s = str(val).strip().strip("\u3000")
    if s.lower() in ["none", "nan", "nat", "null"]:
        return ""
    return s


def extract_record_id(item: dict, rec_body: dict) -> str:
    for src in (item, rec_body):
        if not isinstance(src, dict):
            continue
        for key in ("recordId", "record_id", "Id", "id", "$id", "uniqueId"):
            val = clean_val(src.get(key))
            if val:
                return val
    return ""


def _parse_response_records(data) -> list[dict]:
    if isinstance(data, list):
        raw_items = data
    elif isinstance(data, dict):
        raw_items = data.get("records", data.get("Data", data.get("Records", [])))
    else:
        raw_items = []

    if not isinstance(raw_items, list):
        return []

    parsed = []
    for item in raw_items:
        if not isinstance(item, dict):
            continue
        rec_body = item.get("record", {})
        if not isinstance(rec_body, dict):
            rec_body = {}
        rec_id = extract_record_id(item, rec_body)
        merged = {**item, **rec_body}
        merged["_recordId"] = rec_id
        merged["_detail_url"] = (
            clean_val(merged.get("accessUrl") or merged.get("accessEditUrl") or "")
            or (f"{POCKET_BASE_URL}/apps/{APP_ID}/records/{rec_id}/detail" if rec_id else "")
        )
        parsed.append(merged)
    return parsed


def _run_query_debug(url: str, headers: dict, query_str: str, debug_logs: list[str]) -> list[dict]:
    try:
        resp = requests.get(
            url,
            headers=headers,
            params={"query": query_str} if query_str else None,
            timeout=20,
        )
    except Exception as exc:
        debug_logs.append(f"query='{query_str}' -> 通信例外: {exc}")
        return []

    body_preview = resp.text[:300].replace("\n", " ")
    debug_logs.append(f"query='{query_str}' -> HTTP {resp.status_code} | body={body_preview}")

    if resp.status_code != 200:
        return []

    try:
        data = resp.json()
    except Exception as exc:
        debug_logs.append(f"JSONパース失敗: {exc}")
        return []

    records = _parse_response_records(data)
    debug_logs.append(f"パース後レコード数: {len(records)}")
    return records


@st.cache_data(ttl=60, show_spinner=False)
def fetch_latest_records_ordered_debug(max_fetch: int = DEFAULT_MAX_FETCH) -> tuple[list[dict], str, list[str]]:
    debug_logs: list[str] = []
    if not POCKET_API_KEY:
        raise RuntimeError("Secrets に api_key（または ATPOCKET_API_TOKEN）が設定されていません。")

    url = f"{POCKET_BASE_URL}/api/apps/{APP_ID}/records"
    headers = {
        "X-At-Pocket-API-Key": POCKET_API_KEY,
        "Accept": "application/json",
    }
    debug_logs.append(f"URL={url} | key_len={len(POCKET_API_KEY)}")

    order_queries = [
        "order by recordId desc",
        "order by Id desc",
        "",
    ]

    collected: list[dict] = []
    seen = set()
    used_order = ""

    for ord_q in order_queries:
        first_limit = min(max_fetch, 100)
        q_str = f"{ord_q} limit {first_limit} offset 0".strip()
        batch = _run_query_debug(url, headers, q_str, debug_logs)
        if not batch:
            continue

        used_order = ord_q or "指定なし"
        for r in batch:
            k = r.get("_recordId") or clean_val(r.get(ESTIMATE_NO_FIELD, ""))
            if k and k not in seen:
                seen.add(k)
                collected.append(r)
            if len(collected) >= max_fetch:
                break

        offset = 100
        while len(collected) < max_fetch and len(batch) == 100:
            q_next = f"{ord_q} limit 100 offset {offset}".strip()
            batch = _run_query_debug(url, headers, q_next, debug_logs)
            if not batch:
                break
            for r in batch:
                k = r.get("_recordId") or clean_val(r.get(ESTIMATE_NO_FIELD, ""))
                if k and k not in seen:
                    seen.add(k)
                    collected.append(r)
                if len(collected) >= max_fetch:
                    break
            offset += 100
        break

    return collected[:max_fetch], used_order, debug_logs