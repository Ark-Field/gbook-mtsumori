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
# 1. ページ基本設定・フィールド定数（APPID: 51）
# ==========================================
st.set_page_config(page_title="見積書作成システム（APPID: 51・デバッグ可）", layout="wide")

APP_ID = 51
DEFAULT_POCKET_BASE_URL = "https://app070.at-pocket.com/arkf05_bb"
MAX_QUERY_RECORDS = 1000

# 帳票フィールド定義
ESTIMATE_NO_FIELD = "field-2"          # 見積番号
ESTIMATE_DATE_FIELD = "field-1"      # 見積日
CUSTOMER_FIELD = "field-4"           # 顧客名
CONTACT_FIELD = "field-45"           # 担当者様
TITLE1_FIELD = "field-6"             # 書名①
TITLE2_FIELD = "field-7"             # 書名②

SPEC_FORMAT_FIELD = "field-11"       # 判型
SPEC_KIND_FIELD = "field-9"          # 品種
SPEC_BINDING_FIELD = "field-13"      # 綴方
SPEC_COPIES_FIELD = "field-14"       # 部数
SPEC_PAGES_FIELD = "field-15"        # 総頁数

DETAIL_TABLE_FIELD = "field-16"      # 明細テーブル
D_ITEM_FIELD = "field-16_3"          # 項目
D_PAGES_FIELD = "field-16_4"         # 頁数
D_FORMS_FIELD = "field-16_5"         # 台数
D_UNIT_PRICE_FIELD = "field-16_6"    # 単価
D_AMOUNT_FIELD = "field-16_7"        # 金額
D_NOTE_FIELD = "field-16_9"          # 摘要

UNIT_BOOK_PRICE_FIELD = "field-33"   # 1冊単価
ESTIMATE_AMOUNT_FIELD = "field-35"   # 見積金額（1冊単価×部数）

ADD1_NAME_FIELD = "field-18"         # 追加項目①
ADD1_AMT_FIELD = "field-19"          # 追加項目① 金額
ADD2_NAME_FIELD = "field-20"         # 追加項目②
ADD2_AMT_FIELD = "field-21"          # 追加項目② 金額
ADD3_NAME_FIELD = "field-22"         # 追加項目③
ADD3_AMT_FIELD = "field-23"          # 追加項目③ 金額

ESTIMATE_TOTAL_FIELD = "field-37"    # 見積合計金額
REMARKS_FIELD = "field-38"           # 備考

ROWS_PER_PAGE = 18
DETAIL_ROW_HEIGHT_MM = 8.0
REMARKS_BOX_HEIGHT_MM = 30.0
TAX_NOTE_TEXT = "税別※消費税は含まれておりません"

DEFAULT_COMPANY_INFO = {
    "name": "株式会社 ジーブック",
    "zip": "〒000-0000",
    "address": "埼玉県入間郡三芳町北永井144-1",
    "tel": "TEL 049-259-9701",
}


def _get_pocket_config() -> tuple[str, str, str]:
    api_key = ""
    base_url = DEFAULT_POCKET_BASE_URL
    source_label = "未設定"

    try:
        for k in ("POCKET_API_KEY_51", "ATPOCKET_API_TOKEN_51"):
            if k in st.secrets and st.secrets[k]:
                api_key = str(st.secrets[k]).strip()
                source_label = f"Secrets:{k}"
                break

        if not api_key and "pocket" in st.secrets:
            p_sec = st.secrets["pocket"]
            if isinstance(p_sec, dict):
                for pk in ("api_key_51", "api_key", "API_KEY"):
                    if p_sec.get(pk):
                        api_key = str(p_sec.get(pk)).strip()
                        source_label = f"Secrets:[pocket].{pk}"
                        break

        if not api_key:
            for k in (
                "ATPOCKET_API_TOKEN",
                "POCKET_API_KEY",
                "AT_POCKET_API_KEY",
            ):
                if k in st.secrets and st.secrets[k]:
                    api_key = str(st.secrets[k]).strip()
                    source_label = f"Secrets:{k}"
                    break

        if "pocket" in st.secrets and isinstance(st.secrets["pocket"], dict):
            b_from_sec = (
                st.secrets["pocket"].get("base_url")
                or st.secrets["pocket"].get("BASE_URL")
                or ""
            )
            if str(b_from_sec).strip():
                base_url = str(b_from_sec).strip()

        if "ATPOCKET_BASE_URL" in st.secrets and st.secrets["ATPOCKET_BASE_URL"]:
            base_url = str(st.secrets["ATPOCKET_BASE_URL"]).strip()
    except Exception:
        pass

    return api_key, base_url.rstrip("/"), source_label


# ==========================================
# 2. 日本語フォント登録
# ==========================================
def setup_japanese_font():
    reg_path = "NotoSansJP-Regular.ttf"
    bold_path = "NotoSansJP-Bold.ttf"

    if not os.path.exists(reg_path):
        try:
            urllib.request.urlretrieve(
                "https://github.com/google/fonts/raw/main/ofl/notosansjp/NotoSansJP%5Bwght%5D.ttf",
                reg_path,
            )
        except Exception:
            pass

    if os.path.exists(reg_path):
        try:
            pdfmetrics.registerFont(TTFont("JPFont", reg_path))
            b_target = bold_path if os.path.exists(bold_path) else reg_path
            pdfmetrics.registerFont(TTFont("JPFont-Bold", b_target))
            registerFontFamily("JPFont", normal="JPFont", bold="JPFont-Bold")
            return "JPFont", "JPFont-Bold"
        except Exception:
            pass

    win_font = os.path.join(
        os.environ.get("SystemRoot", "C:\\Windows"), "Fonts", "msgothic.ttc"
    )
    if os.path.exists(win_font):
        try:
            pdfmetrics.registerFont(TTFont("JPFont", win_font, subfontIndex=0))
            pdfmetrics.registerFont(TTFont("JPFont-Bold", win_font, subfontIndex=0))
            registerFontFamily("JPFont", normal="JPFont", bold="JPFont-Bold")
            return "JPFont", "JPFont-Bold"
        except Exception:
            pass

    return "Helvetica", "Helvetica-Bold"


FONT_NAME, BOLD_FONT_NAME = setup_japanese_font()


# ==========================================
# 3. パスワード認証
# ==========================================
def check_password():
    if st.session_state.get("authenticated", False):
        return True

    st.title("🔒 見積書作成システム（APPID: 51・デバッグ可）")
    pw = st.text_input("パスワードを入力してください", type="password")
    if st.button("ログイン"):
        try:
            correct_pw = st.secrets.get("APP_PASSWORD", "gbook")
        except Exception:
            correct_pw = "gbook"
        if pw == correct_pw:
            st.session_state["authenticated"] = True
            st.rerun()
        else:
            st.error("パスワードが正しくありません。")
    return False


# ==========================================
# 4. ＠ポケット API 連携・整形・検索
# ==========================================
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


def parse_number(val_str):
    s = (
        clean_val(val_str)
        .replace(",", "")
        .replace("¥", "")
        .replace("￥", "")
        .replace("円", "")
        .strip()
    )
    if not s:
        return None
    try:
        f = float(s)
        return int(f) if f.is_integer() else f
    except ValueError:
        return None


def fmt_num_or_raw(val_str, prefix: str = "") -> str:
    num = parse_number(val_str)
    if num is None:
        return clean_val(val_str)
    if isinstance(num, int):
        return f"{prefix}{num:,}"
    formatted = f"{num:,.2f}".rstrip("0").rstrip(".")
    return f"{prefix}{formatted}"


def extract_record_id(item: dict, rec_body: dict) -> str:
    for src in (rec_body, item):
        if not isinstance(src, dict):
            continue
        for key in ("recordId", "record_id", "Id", "id", "$id", "uniqueId"):
            val = clean_val(src.get(key))
            if val:
                return val
    return ""


def _extract_raw_list(data) -> list:
    if isinstance(data, list):
        return data
    if isinstance(data, dict):
        for key in ("records", "Data", "Records", "items", "Items"):
            v = data.get(key)
            if isinstance(v, list):
                return v
    return []


def _parse_response_records(
    data, base_url: str = DEFAULT_POCKET_BASE_URL, app_id: int = APP_ID
) -> list[dict]:
    raw_items = _extract_raw_list(data)
    if not raw_items:
        return []

    clean_base = base_url.rstrip("/")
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
        merged["_raw_record"] = item
        merged["_raw_keys"] = sorted(list(merged.keys()))

        direct_url = clean_val(
            merged.get("accessUrl") or merged.get("accessEditUrl") or ""
        )
        if direct_url:
            merged["_detail_url"] = direct_url
        elif rec_id:
            merged["_detail_url"] = f"{clean_base}/apps/{app_id}/records/{rec_id}/detail"
        else:
            merged["_detail_url"] = ""
        parsed.append(merged)
    return parsed


def _get_detail_rows(rec: dict) -> list[dict]:
    raw_sub = rec.get(DETAIL_TABLE_FIELD, [])
    if isinstance(raw_sub, dict):
        raw_sub = raw_sub.get("value", raw_sub.get("records", []))
    if not isinstance(raw_sub, list):
        return []

    rows = []
    for row_item in raw_sub:
        if not isinstance(row_item, dict):
            continue
        r_body = row_item.get("record", row_item.get("value", row_item))
        if isinstance(r_body, dict):
            rows.append(
                {
                    "item": clean_val(r_body.get(D_ITEM_FIELD, "")),
                    "pages": clean_val(r_body.get(D_PAGES_FIELD, "")),
                    "forms": clean_val(r_body.get(D_FORMS_FIELD, "")),
                    "unit_price": clean_val(r_body.get(D_UNIT_PRICE_FIELD, "")),
                    "amount": clean_val(r_body.get(D_AMOUNT_FIELD, "")),
                    "note": clean_val(r_body.get(D_NOTE_FIELD, "")),
                }
            )
    return rows


def normalize_estimate_record(rec: dict) -> dict:
    rec_id = clean_val(rec.get("_recordId", ""))
    estimate_no = clean_val(rec.get(ESTIMATE_NO_FIELD, ""))
    est_date = clean_val(rec.get(ESTIMATE_DATE_FIELD, ""))
    customer = clean_val(rec.get(CUSTOMER_FIELD, "")) or "（顧客名未設定）"
    contact = clean_val(rec.get(CONTACT_FIELD, ""))
    title1 = clean_val(rec.get(TITLE1_FIELD, ""))
    title2 = clean_val(rec.get(TITLE2_FIELD, ""))

    spec_format = clean_val(rec.get(SPEC_FORMAT_FIELD, ""))
    spec_kind = clean_val(rec.get(SPEC_KIND_FIELD, ""))
    spec_binding = clean_val(rec.get(SPEC_BINDING_FIELD, ""))
    spec_copies = clean_val(rec.get(SPEC_COPIES_FIELD, ""))
    spec_pages = clean_val(rec.get(SPEC_PAGES_FIELD, ""))

    details = _get_detail_rows(rec)

    unit_book_price = clean_val(rec.get(UNIT_BOOK_PRICE_FIELD, ""))
    estimate_amount = clean_val(rec.get(ESTIMATE_AMOUNT_FIELD, ""))

    add_items = [
        (
            clean_val(rec.get(ADD1_NAME_FIELD, "")),
            clean_val(rec.get(ADD1_AMT_FIELD, "")),
        ),
        (
            clean_val(rec.get(ADD2_NAME_FIELD, "")),
            clean_val(rec.get(ADD2_AMT_FIELD, "")),
        ),
        (
            clean_val(rec.get(ADD3_NAME_FIELD, "")),
            clean_val(rec.get(ADD3_AMT_FIELD, "")),
        ),
    ]

    estimate_total = clean_val(rec.get(ESTIMATE_TOTAL_FIELD, ""))
    remarks = clean_val(rec.get(REMARKS_FIELD, ""))

    label_parts = [
        p
        for p in [
            f"No.{estimate_no}" if estimate_no else (f"ID:{rec_id}" if rec_id else ""),
            est_date,
            customer,
            title1 or title2,
        ]
        if p
    ]
    display_label = " ／ ".join(label_parts) if label_parts else "見積レコード"

    return {
        "record_id": rec_id,
        "estimate_no": estimate_no,
        "display_label": display_label,
        "detail_url": clean_val(rec.get("_detail_url", "")),
        "estimate_date": est_date,
        "customer": customer,
        "contact": contact,
        "title1": title1,
        "title2": title2,
        "spec_format": spec_format,
        "spec_kind": spec_kind,
        "spec_binding": spec_binding,
        "spec_copies": spec_copies,
        "spec_pages": spec_pages,
        "details": details,
        "unit_book_price": unit_book_price,
        "estimate_amount": estimate_amount,
        "add_items": add_items,
        "estimate_total": estimate_total,
        "remarks": remarks,
        "raw_keys": rec.get("_raw_keys", []),
        "raw_record": rec.get("_raw_record", rec),
    }


def _build_direct_no_queries(target_no: str) -> list[str]:
    esc = target_no.replace("\\", "\\\\").replace('"', '\\"')
    queries = [f'{ESTIMATE_NO_FIELD} = "{esc}"']
    if target_no.isdigit():
        queries.append(f"{ESTIMATE_NO_FIELD} = {target_no}")
    return queries


def _fetch_records_impl(
    api_key: str,
    base_url: str,
    app_id: int,
    target_no: str,
    max_records: int,
) -> tuple[list[dict], str, bool, str]:
    if not api_key:
        raise RuntimeError(
            "API キーが未設定です。サイドバーの「APIキー直接入力」に入れるか、Secrets に設定してください。"
        )

    clean_base = base_url.rstrip("/")
    url = f"{clean_base}/api/apps/{app_id}/records"
    headers = {
        "X-At-Pocket-API-Key": api_key,
        "Accept": "application/json",
    }

    matched_base_query = ""
    first_batch: list[dict] = []
    last_status_info = ""
    found_200 = False

    clean_no = clean_val(target_no)
    if clean_no:
        for dq in _build_direct_no_queries(clean_no):
            test_q = f"{dq} limit 100 offset 0"
            resp = requests.get(url, headers=headers, params={"query": test_q}, timeout=25)
            body_snippet = resp.text[:240].replace("\n", " ") if resp.text else ""
            last_status_info = f"HTTP {resp.status_code} (query='{test_q}') {body_snippet}"
            if resp.status_code == 200:
                found_200 = True
                try:
                    payload = resp.json()
                except Exception:
                    payload = {}
                batch = _parse_response_records(payload, base_url=clean_base, app_id=app_id)
                if batch:
                    matched_base_query = dq
                    first_batch = batch
                    break

    if not first_batch:
        latest_order_candidates = [
            "order by Id desc",
            "order by recordId desc",
            f"order by {ESTIMATE_DATE_FIELD} desc",
            "order by createdAt desc",
            "",
        ]
        for fb_q in latest_order_candidates:
            test_q = f"{fb_q} limit 100 offset 0".strip()
            resp = requests.get(url, headers=headers, params={"query": test_q}, timeout=25)
            body_snippet = resp.text[:240].replace("\n", " ") if resp.text else ""
            last_status_info = f"HTTP {resp.status_code} (query='{test_q}') {body_snippet}"
            if resp.status_code == 200:
                found_200 = True
                try:
                    payload = resp.json()
                except Exception:
                    payload = {}
                batch = _parse_response_records(payload, base_url=clean_base, app_id=app_id)
                if batch:
                    matched_base_query = fb_q
                    first_batch = batch
                    break

    if not found_200 or not first_batch:
        return [], matched_base_query, False, last_status_info

    collected: list[dict] = []
    limit = 100
    offset = 0
    hit_limit = False
    current_batch = first_batch

    while len(collected) < max_records:
        if offset > 0:
            paged_q = f"{matched_base_query} limit {limit} offset {offset}".strip()
            resp = requests.get(url, headers=headers, params={"query": paged_q}, timeout=25)
            if resp.status_code != 200:
                break
            try:
                payload = resp.json()
            except Exception:
                break
            current_batch = _parse_response_records(
                payload, base_url=clean_base, app_id=app_id
            )

        if not current_batch:
            break

        for r in current_batch:
            collected.append(r)
            if len(collected) >= max_records:
                hit_limit = True
                break

        if hit_limit or len(current_batch) < limit:
            break

        offset += limit
        if offset >= max_records:
            hit_limit = True
            break

    return collected[:max_records], matched_base_query, hit_limit, last_status_info


@st.cache_data(ttl=60, show_spinner=False)
def _fetch_records_cached(
    api_key: str,
    base_url: str,
    app_id: int,
    target_no: str,
    max_records: int,
) -> tuple[list[dict], str, bool, str]:
    return _fetch_records_impl(api_key, base_url, app_id, target_no, max_records)


def fetch_estimate_records(
    override_api_key: str = "",
    override_base_url: str = "",
    target_no: str = "",
    max_records: int = MAX_QUERY_RECORDS,
    bypass_cache: bool = False,
) -> tuple[list[dict], str, bool, str, str]:
    secret_key, secret_base, secret_src = _get_pocket_config()
    active_key = override_api_key.strip() or secret_key
    active_base = (override_base_url.strip() or secret_base).rstrip("/")
    key_source = "画面直接入力（最優先）" if override_api_key.strip() else secret_src

    if bypass_cache:
        raw_records, matched_q, hit_limit, status_info = _fetch_records_impl(
            api_key=active_key,
            base_url=active_base,
            app_id=APP_ID,
            target_no=clean_val(target_no),
            max_records=max_records,
        )
    else:
        raw_records, matched_q, hit_limit, status_info = _fetch_records_cached(
            api_key=active_key,
            base_url=active_base,
            app_id=APP_ID,
            target_no=clean_val(target_no),
            max_records=max_records,
        )

    normalized = [normalize_estimate_record(r) for r in raw_records]
    return normalized, matched_q, hit_limit, status_info, key_source


def search_by_estimate_no(estimates: list[dict], target_no: str) -> tuple[list[dict], str]:
    """
    見積番号（field-2）で検索する。
    1. 完全一致があればそれを返す
    2. なければ部分一致（大文字小文字無視・前後空白除去）で返す
    3. それでもなければ全件返す
    """
    q = clean_val(target_no)
    if not q:
        return estimates, "all"

    exact = [e for e in estimates if clean_val(e.get("estimate_no", "")) == q]
    if exact:
        return exact, "exact"

    q_low = q.lower()
    partial = [
        e for e in estimates if q_low in clean_val(e.get("estimate_no", "")).lower()
    ]
    if partial:
        return partial, "partial"

    return estimates, "none"


def get_query_param_no() -> str:
    try:
        raw = st.query_params.get("no", "")
        if isinstance(raw, list):
            raw = raw[0] if raw else ""
        return clean_val(raw)
    except Exception:
        return ""


def _sync_main_search_input():
    st.session_state["estimate_no_search"] = st.session_state.get(
        "main_estimate_no_input", ""
    )


# ==========================================
# 5. PDF 生成（ReportLab：A4縦・18行×8mm・次ページ繰越・備考3cm）
# ==========================================
def draw_estimate_page(
    c,
    est: dict,
    company_info: dict,
    page_idx: int,
    total_pages: int,
    page_rows: list[dict],
    is_last_page: bool,
):
    page_w, page_h = A4
    margin_x = 12 * mm
    margin_top = 10 * mm
    usable_w = page_w - margin_x * 2
    top_y = page_h - margin_top

    navy = colors.HexColor("#1E3A8A")
    slate_line = colors.HexColor("#64748B")
    soft_blue = colors.HexColor("#EFF6FF")
    header_bg = colors.HexColor("#1E3A8A")
    zebra_bg = colors.HexColor("#F8FAFC")
    ink = colors.HexColor("#0F172A")

    c.setFillColor(navy)
    c.setFont(BOLD_FONT_NAME, 17)
    c.drawCentredString(page_w / 2, top_y - 6 * mm, "御 見 積 書")

    c.setFillColor(ink)
    c.setFont(BOLD_FONT_NAME, 8.2)
    no_str = est["estimate_no"] or "—"
    est_date_disp = est["estimate_date"] or "—"
    c.drawRightString(
        page_w - margin_x,
        top_y - 2.5 * mm,
        f"見積No：{no_str} 見積日：{est_date_disp}",
    )
    c.setFont(FONT_NAME, 7.5)
    c.drawRightString(page_w - margin_x, top_y - 7.5 * mm, f"Page {page_idx} / {total_pages}")

    cust_y = top_y - 16 * mm
    c.setFillColor(ink)
    c.setFont(BOLD_FONT_NAME, 12.5)
    c.drawString(margin_x, cust_y, f"{est['customer']}  御中")
    c.setStrokeColor(navy)
    c.setLineWidth(1.0)
    c.line(margin_x, cust_y - 1.8 * mm, margin_x + 95 * mm, cust_y - 1.8 * mm)

    c.setFont(BOLD_FONT_NAME, 9.0)
    contact_str = f"ご担当者様：{est['contact']} 様" if est["contact"] else "ご担当者様："
    c.drawString(margin_x, cust_y - 7 * mm, contact_str)

    c.setFont(FONT_NAME, 8.0)
    c.drawString(margin_x, cust_y - 12.5 * mm, "下記の通り御見積申し上げます。")

    comp_x = margin_x + usable_w - 72 * mm
    c.setFillColor(navy)
    c.setFont(BOLD_FONT_NAME, 10.5)
    c.drawString(comp_x, cust_y, company_info["name"])
    c.setFillColor(ink)
    c.setFont(FONT_NAME, 7.8)
    if company_info.get("zip") or company_info.get("address"):
        c.drawString(
            comp_x,
            cust_y - 5.2 * mm,
            f"{company_info.get('zip', '')} {company_info.get('address', '')}".strip(),
        )
    if company_info.get("tel"):
        c.drawString(comp_x, cust_y - 10.0 * mm, company_info["tel"])

    title_box_top = top_y - 31.5 * mm
    title_row_h = 6.5 * mm
    label_w = 18 * mm
    val_w = usable_w - label_w

    for idx_t, (lbl_t, txt_t) in enumerate(
        [("書名①", est["title1"]), ("書名②", est["title2"])]
    ):
        y_top = title_box_top - idx_t * title_row_h
        y_bot = y_top - title_row_h

        c.setFillColor(soft_blue)
        c.rect(margin_x, y_bot, label_w, title_row_h, fill=1, stroke=0)
        c.setFillColor(colors.white)
        c.rect(margin_x + label_w, y_bot, val_w, title_row_h, fill=1, stroke=0)

        c.setStrokeColor(navy)
        c.setLineWidth(0.7)
        c.rect(margin_x, y_bot, usable_w, title_row_h)
        c.line(margin_x + label_w, y_top, margin_x + label_w, y_bot)

        c.setFillColor(navy)
        c.setFont(BOLD_FONT_NAME, 8.2)
        c.drawCentredString(margin_x + label_w / 2, y_bot + 2.0 * mm, lbl_t)

        c.setFillColor(ink)
        c.setFont(BOLD_FONT_NAME, 9.0)
        c.drawString(margin_x + label_w + 2.5 * mm, y_bot + 2.0 * mm, txt_t[:58])

    spec_top = title_box_top - title_row_h * 2 - 2.0 * mm
    spec_h = 11.5 * mm
    spec_cols = [
        ("判型", est["spec_format"], 34 * mm),
        ("品種", est["spec_kind"], 38 * mm),
        ("綴方", est["spec_binding"], 36 * mm),
        ("部数", est["spec_copies"], 38 * mm),
        ("総頁数", est["spec_pages"], usable_w - (34 + 38 + 36 + 38) * mm),
    ]

    sx = margin_x
    for s_lbl, s_val, sw in spec_cols:
        sh_hdr = 4.5 * mm
        sh_val = spec_h - sh_hdr
        c.setFillColor(soft_blue)
        c.rect(sx, spec_top - sh_hdr, sw, sh_hdr, fill=1, stroke=0)
        c.setFillColor(colors.white)
        c.rect(sx, spec_top - spec_h, sw, sh_val, fill=1, stroke=0)

        c.setStrokeColor(navy)
        c.setLineWidth(0.6)
        c.rect(sx, spec_top - spec_h, sw, spec_h)
        c.line(sx, spec_top - sh_hdr, sx + sw, spec_top - sh_hdr)

        c.setFillColor(navy)
        c.setFont(BOLD_FONT_NAME, 7.2)
        c.drawCentredString(sx + sw / 2, spec_top - sh_hdr + 1.2 * mm, s_lbl)

        c.setFillColor(ink)
        c.setFont(BOLD_FONT_NAME, 8.2)
        c.drawCentredString(sx + sw / 2, spec_top - spec_h + 2.0 * mm, s_val[:20])
        sx += sw

    tbl_top = spec_top - spec_h - 2.5 * mm
    tbl_hdr_h = 6.0 * mm
    row_h = DETAIL_ROW_HEIGHT_MM * mm

    d_cols = [
        ("項目", 56 * mm),
        ("頁数", 18 * mm),
        ("台数", 18 * mm),
        ("単価", 24 * mm),
        ("金額", 26 * mm),
        ("摘要", usable_w - (56 + 18 + 18 + 24 + 26) * mm),
    ]
    col_x = [margin_x]
    for _, dw in d_cols:
        col_x.append(col_x[-1] + dw)

    c.setFillColor(header_bg)
    c.rect(margin_x, tbl_top - tbl_hdr_h, usable_w, tbl_hdr_h, fill=1, stroke=0)
    c.setStrokeColor(navy)
    c.setLineWidth(0.8)
    c.rect(margin_x, tbl_top - tbl_hdr_h, usable_w, tbl_hdr_h)

    c.setFillColor(colors.white)
    c.setFont(BOLD_FONT_NAME, 8.0)
    for i, (h_lbl, hw) in enumerate(d_cols):
        if i > 0:
            c.setStrokeColor(colors.HexColor("#93C5FD"))
            c.setLineWidth(0.4)
            c.line(col_x[i], tbl_top, col_x[i], tbl_top - tbl_hdr_h)
        c.drawCentredString(col_x[i] + hw / 2, tbl_top - tbl_hdr_h + 1.8 * mm, h_lbl)

    curr_y = tbl_top - tbl_hdr_h
    for r_idx in range(ROWS_PER_PAGE):
        y_bot = curr_y - row_h
        if r_idx % 2 == 1:
            c.setFillColor(zebra_bg)
            c.rect(margin_x, y_bot, usable_w, row_h, fill=1, stroke=0)

        c.setStrokeColor(navy)
        c.setLineWidth(0.55)
        c.rect(margin_x, y_bot, usable_w, row_h)

        c.setStrokeColor(slate_line)
        c.setLineWidth(0.35)
        for i in range(1, len(d_cols)):
            c.line(col_x[i], curr_y, col_x[i], y_bot)

        if r_idx < len(page_rows):
            dr = page_rows[r_idx]
            mid_y = y_bot + (row_h - 2.6 * mm) / 2
            c.setFillColor(ink)
            c.setFont(FONT_NAME, 8.0)
            c.drawString(col_x[0] + 2.0 * mm, mid_y, dr["item"][:28])
            c.drawRightString(
                col_x[1] + d_cols[1][1] - 2.0 * mm, mid_y, fmt_num_or_raw(dr["pages"])
            )
            c.drawRightString(
                col_x[2] + d_cols[2][1] - 2.0 * mm, mid_y, fmt_num_or_raw(dr["forms"])
            )
            c.drawRightString(
                col_x[3] + d_cols[3][1] - 2.0 * mm,
                mid_y,
                fmt_num_or_raw(dr["unit_price"]),
            )
            c.setFont(BOLD_FONT_NAME, 8.2)
            c.drawRightString(
                col_x[4] + d_cols[4][1] - 2.0 * mm, mid_y, fmt_num_or_raw(dr["amount"])
            )
            c.setFont(FONT_NAME, 7.6)
            c.drawString(col_x[5] + 2.0 * mm, mid_y, dr["note"][:24])

        curr_y = y_bot

    bot_area_top = curr_y - 2.5 * mm
    left_w = 104 * mm
    right_w = usable_w - left_w - 3 * mm
    right_x = margin_x + left_w + 3 * mm

    sub_box_h = 12.0 * mm
    sub_y_bot = bot_area_top - sub_box_h
    c.setFillColor(soft_blue)
    c.rect(margin_x, sub_y_bot, left_w, sub_box_h, fill=1, stroke=0)
    c.setStrokeColor(navy)
    c.setLineWidth(0.7)
    c.rect(margin_x, sub_y_bot, left_w, sub_box_h)
    c.line(margin_x + left_w / 2, bot_area_top, margin_x + left_w / 2, sub_y_bot)

    c.setFillColor(navy)
    c.setFont(BOLD_FONT_NAME, 7.3)
    c.drawString(margin_x + 2.0 * mm, bot_area_top - 3.8 * mm, "小計 単価（1冊単価）")
    c.drawString(
        margin_x + left_w / 2 + 2.0 * mm,
        bot_area_top - 3.8 * mm,
        "1冊単価×部数＝見積金額",
    )

    c.setFillColor(ink)
    c.setFont(BOLD_FONT_NAME, 9.5)
    c.drawRightString(
        margin_x + left_w / 2 - 2.5 * mm,
        sub_y_bot + 2.2 * mm,
        fmt_num_or_raw(est["unit_book_price"], "¥") if is_last_page else "（次頁）",
    )
    c.drawRightString(
        margin_x + left_w - 2.5 * mm,
        sub_y_bot + 2.2 * mm,
        fmt_num_or_raw(est["estimate_amount"], "¥") if is_last_page else "（次頁）",
    )

    rem_h = REMARKS_BOX_HEIGHT_MM * mm
    rem_y_bot = sub_y_bot - 2.0 * mm - rem_h
    rem_hdr_h = 5.0 * mm

    c.setFillColor(soft_blue)
    c.rect(margin_x, rem_y_bot + rem_h - rem_hdr_h, left_w, rem_hdr_h, fill=1, stroke=0)
    c.setStrokeColor(navy)
    c.setLineWidth(0.7)
    c.rect(margin_x, rem_y_bot, left_w, rem_h)
    c.line(
        margin_x,
        rem_y_bot + rem_h - rem_hdr_h,
        margin_x + left_w,
        rem_y_bot + rem_h - rem_hdr_h,
    )

    c.setFillColor(navy)
    c.setFont(BOLD_FONT_NAME, 7.5)
    c.drawString(margin_x + 2.0 * mm, rem_y_bot + rem_h - 3.6 * mm, "備考")

    c.setFillColor(ink)
    c.setFont(FONT_NAME, 7.8)
    rem_lines = (est["remarks"] or "").splitlines()
    wrapped_rem: list[str] = []
    for ln in rem_lines:
        if not ln:
            wrapped_rem.append("")
        else:
            for pos in range(0, len(ln), 38):
                wrapped_rem.append(ln[pos : pos + 38])
    for idx_r, r_txt in enumerate(wrapped_rem[:6]):
        c.drawString(
            margin_x + 2.5 * mm,
            rem_y_bot + rem_h - rem_hdr_h - 4.0 * mm - idx_r * 3.8 * mm,
            r_txt,
        )

    add_labels = ["追加項目①", "追加項目②", "追加項目③"]
    add_row_h = 7.0 * mm
    add_name_w = right_w * 0.56

    r_curr_y = bot_area_top
    for i_a in range(3):
        y_b = r_curr_y - add_row_h
        a_name, a_amt = est["add_items"][i_a]
        c.setFillColor(colors.white)
        c.rect(right_x, y_b, right_w, add_row_h, fill=1, stroke=0)
        c.setStrokeColor(navy)
        c.setLineWidth(0.6)
        c.rect(right_x, y_b, right_w, add_row_h)
        c.line(right_x + add_name_w, r_curr_y, right_x + add_name_w, y_b)

        c.setFillColor(navy)
        c.setFont(BOLD_FONT_NAME, 7.2)
        c.drawString(right_x + 1.5 * mm, y_b + 4.3 * mm, add_labels[i_a])
        c.setFillColor(ink)
        c.setFont(FONT_NAME, 7.6)
        c.drawString(right_x + 1.5 * mm, y_b + 1.2 * mm, a_name[:22])

        c.setFont(BOLD_FONT_NAME, 8.2)
        c.drawRightString(
            right_x + right_w - 2.0 * mm,
            y_b + 2.2 * mm,
            fmt_num_or_raw(a_amt, "¥") if is_last_page else "—",
        )
        r_curr_y = y_b

    tot_h = 12.5 * mm
    tot_y_bot = r_curr_y - 1.5 * mm - tot_h
    c.setFillColor(soft_blue)
    c.rect(right_x, tot_y_bot, right_w, tot_h, fill=1, stroke=0)
    c.setStrokeColor(navy)
    c.setLineWidth(1.0)
    c.rect(right_x, tot_y_bot, right_w, tot_h)

    c.setFillColor(navy)
    c.setFont(BOLD_FONT_NAME, 8.2)
    c.drawString(right_x + 2.5 * mm, tot_y_bot + tot_h - 4.2 * mm, "見積合計金額")

    c.setFont(BOLD_FONT_NAME, 12.0)
    c.drawRightString(
        right_x + right_w - 2.5 * mm,
        tot_y_bot + 2.2 * mm,
        fmt_num_or_raw(est["estimate_total"], "¥") if is_last_page else "（次頁）",
    )

    c.setFillColor(navy)
    c.setFont(BOLD_FONT_NAME, 7.8)
    c.drawRightString(
        right_x + right_w,
        tot_y_bot - 4.2 * mm,
        TAX_NOTE_TEXT,
    )


def generate_estimate_pdf_bytes(estimates: list[dict], company_info: dict) -> bytes:
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)

    for est in estimates:
        rows = est["details"]
        chunks = [
            rows[i : i + ROWS_PER_PAGE] for i in range(0, len(rows), ROWS_PER_PAGE)
        ] or [[]]
        total_pages = len(chunks)
        for p_idx, chunk in enumerate(chunks, start=1):
            draw_estimate_page(
                c=c,
                est=est,
                company_info=company_info,
                page_idx=p_idx,
                total_pages=total_pages,
                page_rows=chunk,
                is_last_page=(p_idx == total_pages),
            )
            c.showPage()

    c.save()
    buf.seek(0)
    return buf.getvalue()


# ==========================================
# 6. Excel 生成（OpenPyXL：A4縦・18行×8mm・次ページ繰越・備考3cm）
# ==========================================
def build_estimate_excel_block(
    ws,
    start_row: int,
    est: dict,
    company_info: dict,
    page_idx: int,
    total_pages: int,
    page_rows: list[dict],
    is_last_page: bool,
) -> int:
    font_title = Font(name="Meiryo UI", size=15, bold=True, color="1E3A8A")
    font_cust = Font(name="Meiryo UI", size=11, bold=True, color="0F172A")
    font_bold = Font(name="Meiryo UI", size=8.5, bold=True, color="1E3A8A")
    font_reg = Font(name="Meiryo UI", size=8.5, bold=False, color="0F172A")
    font_small = Font(name="Meiryo UI", size=7.8, bold=False, color="0F172A")
    font_total = Font(name="Meiryo UI", size=11, bold=True, color="1E3A8A")
    font_hdr_w = Font(name="Meiryo UI", size=8.5, bold=True, color="FFFFFF")

    fill_hdr = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    fill_soft = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

    thin = Side(border_style="thin", color="64748B")
    med = Side(border_style="medium", color="1E3A8A")

    def set_cell(
        r_i,
        c_i,
        val=None,
        font=None,
        fill=None,
        border=None,
        alignment=None,
        num_format=None,
    ):
        cell = ws.cell(row=r_i, column=c_i)
        if val is not None and not isinstance(cell, MergedCell):
            cell.value = val
        if font is not None:
            cell.font = font
        if fill is not None:
            cell.fill = fill
        if border is not None:
            cell.border = border
        if alignment is not None:
            cell.alignment = alignment
        if num_format is not None and not isinstance(cell, MergedCell):
            cell.number_format = num_format
        return cell

    r = start_row
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    set_cell(
        r,
        1,
        val="御 見 積 書",
        font=font_title,
        alignment=Alignment(horizontal="center", vertical="center"),
    )
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
    set_cell(
        r,
        4,
        val=f"見積No：{est['estimate_no'] or '—'} 見積日：{est['estimate_date'] or '—'} (Page {page_idx}/{total_pages})",
        font=font_bold,
        alignment=Alignment(horizontal="right", vertical="center"),
    )
    ws.row_dimensions[r].height = 24

    r2 = r + 1
    r3 = r + 2
    r4 = r + 3
    ws.row_dimensions[r2].height = 20
    ws.row_dimensions[r3].height = 17
    ws.row_dimensions[r4].height = 17

    ws.merge_cells(start_row=r2, start_column=1, end_row=r2, end_column=3)
    set_cell(
        r2,
        1,
        val=f"{est['customer']}  御中",
        font=font_cust,
        alignment=Alignment(horizontal="left", vertical="center"),
    )
    for cc in range(1, 4):
        set_cell(r2, cc, border=Border(bottom=med))

    ws.merge_cells(start_row=r3, start_column=1, end_row=r3, end_column=3)
    set_cell(
        r3,
        1,
        val=f"ご担当者様：{est['contact']} 様" if est["contact"] else "ご担当者様：",
        font=font_bold,
        alignment=Alignment(horizontal="left", vertical="center"),
    )

    ws.merge_cells(start_row=r4, start_column=1, end_row=r4, end_column=3)
    set_cell(
        r4,
        1,
        val="下記の通り御見積申し上げます。",
        font=font_small,
        alignment=Alignment(horizontal="left", vertical="center"),
    )

    ws.merge_cells(start_row=r2, start_column=5, end_row=r2, end_column=6)
    set_cell(
        r2,
        5,
        val=company_info["name"],
        font=font_bold,
        alignment=Alignment(horizontal="left", vertical="center"),
    )
    ws.merge_cells(start_row=r3, start_column=5, end_row=r3, end_column=6)
    set_cell(
        r3,
        5,
        val=f"{company_info.get('zip', '')} {company_info.get('address', '')}".strip(),
        font=font_small,
        alignment=Alignment(horizontal="left", vertical="center"),
    )
    ws.merge_cells(start_row=r4, start_column=5, end_row=r4, end_column=6)
    set_cell(
        r4,
        5,
        val=company_info.get("tel", ""),
        font=font_small,
        alignment=Alignment(horizontal="left", vertical="center"),
    )

    t1_r = r4 + 1
    t2_r = r4 + 2
    ws.row_dimensions[t1_r].height = 19
    ws.row_dimensions[t2_r].height = 19

    for tr_idx, (t_lbl, t_val) in enumerate(
        [("書名①", est["title1"]), ("書名②", est["title2"])]
    ):
        rr = t1_r + tr_idx
        ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
        set_cell(
            rr,
            1,
            val=t_lbl,
            font=font_bold,
            fill=fill_soft,
            alignment=Alignment(horizontal="center", vertical="center"),
        )
        set_cell(
            rr,
            2,
            val=t_val,
            font=font_bold,
            alignment=Alignment(horizontal="left", vertical="center"),
        )
        for cc in range(1, 7):
            set_cell(
                rr,
                cc,
                border=Border(
                    top=med if rr == t1_r else thin,
                    bottom=med if rr == t2_r else thin,
                    left=med if cc == 1 else thin,
                    right=med if cc == 6 else thin,
                ),
            )

    sp_lbl_r = t2_r + 1
    sp_val_r = t2_r + 2
    ws.row_dimensions[sp_lbl_r].height = 14
    ws.row_dimensions[sp_val_r].height = 18

    ws.merge_cells(start_row=sp_lbl_r, start_column=5, end_row=sp_lbl_r, end_column=6)
    ws.merge_cells(start_row=sp_val_r, start_column=5, end_row=sp_val_r, end_column=6)

    spec_defs = [
        (1, "判型", est["spec_format"]),
        (2, "品種", est["spec_kind"]),
        (3, "綴方", est["spec_binding"]),
        (4, "部数", est["spec_copies"]),
        (5, "総頁数", est["spec_pages"]),
    ]
    for c_i, s_l, s_v in spec_defs:
        set_cell(
            sp_lbl_r,
            c_i,
            val=s_l,
            font=font_bold,
            fill=fill_soft,
            alignment=Alignment(horizontal="center", vertical="center"),
        )
        num_v = parse_number(s_v)
        set_cell(
            sp_val_r,
            c_i,
            val=num_v if num_v is not None else s_v,
            font=font_bold,
            num_format="#,##0" if isinstance(num_v, (int, float)) else None,
            alignment=Alignment(horizontal="center", vertical="center"),
        )

    for rr in (sp_lbl_r, sp_val_r):
        for cc in range(1, 7):
            set_cell(
                rr,
                cc,
                border=Border(
                    top=med if rr == sp_lbl_r else thin,
                    bottom=med if rr == sp_val_r else thin,
                    left=med if cc == 1 else thin,
                    right=med if cc == 6 else thin,
                ),
            )

    hdr_r = sp_val_r + 1
    ws.row_dimensions[hdr_r].height = 18
    headers = ["項目", "頁数", "台数", "単価", "金額", "摘要"]
    for c_i, h_t in enumerate(headers, start=1):
        set_cell(
            hdr_r,
            c_i,
            val=h_t,
            font=font_hdr_w,
            fill=fill_hdr,
            alignment=Alignment(horizontal="center", vertical="center"),
            border=Border(
                top=med,
                bottom=med,
                left=med if c_i == 1 else thin,
                right=med if c_i == 6 else thin,
            ),
        )

    detail_row_pt = DETAIL_ROW_HEIGHT_MM * 2.83465
    for idx_r in range(ROWS_PER_PAGE):
        rr = hdr_r + 1 + idx_r
        ws.row_dimensions[rr].height = detail_row_pt
        r_fill = fill_zebra if idx_r % 2 == 1 else None

        for cc in range(1, 7):
            set_cell(
                rr,
                cc,
                font=font_reg,
                fill=r_fill,
                border=Border(
                    top=thin,
                    bottom=thin,
                    left=med if cc == 1 else thin,
                    right=med if cc == 6 else thin,
                ),
            )

        if idx_r < len(page_rows):
            dr = page_rows[idx_r]
            set_cell(
                rr,
                1,
                val=dr["item"],
                font=font_reg,
                alignment=Alignment(horizontal="left", vertical="center"),
            )
            for col_idx, key_n in [(2, "pages"), (3, "forms"), (4, "unit_price"), (5, "amount")]:
                nv = parse_number(dr[key_n])
                set_cell(
                    rr,
                    col_idx,
                    val=nv if nv is not None else dr[key_n],
                    font=font_bold if col_idx == 5 else font_reg,
                    num_format="#,##0" if isinstance(nv, (int, float)) else None,
                    alignment=Alignment(horizontal="right", vertical="center"),
                )
            set_cell(
                rr,
                6,
                val=dr["note"],
                font=font_small,
                alignment=Alignment(horizontal="left", vertical="center"),
            )

    bot_top = hdr_r + ROWS_PER_PAGE + 1
    ws.row_dimensions[bot_top].height = 14
    ws.row_dimensions[bot_top + 1].height = 18

    ws.merge_cells(start_row=bot_top, start_column=1, end_row=bot_top, end_column=2)
    ws.merge_cells(start_row=bot_top, start_column=3, end_row=bot_top, end_column=3)
    ws.merge_cells(start_row=bot_top + 1, start_column=1, end_row=bot_top + 1, end_column=2)
    ws.merge_cells(start_row=bot_top + 1, start_column=3, end_row=bot_top + 1, end_column=3)

    set_cell(
        bot_top,
        1,
        val="小計 単価（1冊単価）",
        font=font_bold,
        fill=fill_soft,
        alignment=Alignment(horizontal="center", vertical="center"),
    )
    set_cell(
        bot_top,
        3,
        val="1冊単価×部数＝見積金額",
        font=font_bold,
        fill=fill_soft,
        alignment=Alignment(horizontal="center", vertical="center"),
    )

    ubp_num = parse_number(est["unit_book_price"])
    eamt_num = parse_number(est["estimate_amount"])
    set_cell(
        bot_top + 1,
        1,
        val=(ubp_num if ubp_num is not None else est["unit_book_price"]) if is_last_page else "（次頁）",
        font=font_bold,
        num_format="¥#,##0" if (is_last_page and isinstance(ubp_num, (int, float))) else None,
        alignment=Alignment(horizontal="right", vertical="center"),
    )
    set_cell(
        bot_top + 1,
        3,
        val=(eamt_num if eamt_num is not None else est["estimate_amount"]) if is_last_page else "（次頁）",
        font=font_bold,
        num_format="¥#,##0" if (is_last_page and isinstance(eamt_num, (int, float))) else None,
        alignment=Alignment(horizontal="right", vertical="center"),
    )

    for rr in (bot_top, bot_top + 1):
        for cc in range(1, 4):
            set_cell(
                rr,
                cc,
                border=Border(
                    top=med if rr == bot_top else thin,
                    bottom=med if rr == bot_top + 1 else thin,
                    left=med if cc == 1 else thin,
                    right=med if cc == 3 else thin,
                ),
            )

    add_labels = ["追加項目①", "追加項目②", "追加項目③"]
    for i_a in range(3):
        ar = bot_top + i_a
        ws.row_dimensions[ar].height = max(ws.row_dimensions[ar].height or 16, 18)
        ws.merge_cells(start_row=ar, start_column=4, end_row=ar, end_column=5)
        a_name, a_amt = est["add_items"][i_a]
        disp_a_lbl = f"{add_labels[i_a]}：{a_name}" if a_name else add_labels[i_a]
        set_cell(
            ar,
            4,
            val=disp_a_lbl,
            font=font_small,
            alignment=Alignment(horizontal="left", vertical="center"),
        )
        amt_n = parse_number(a_amt)
        set_cell(
            ar,
            6,
            val=(amt_n if amt_n is not None else a_amt) if is_last_page else None,
            font=font_bold,
            num_format="¥#,##0" if (is_last_page and isinstance(amt_n, (int, float))) else None,
            alignment=Alignment(horizontal="right", vertical="center"),
        )
        for cc in range(4, 7):
            set_cell(
                ar,
                cc,
                border=Border(
                    top=med if i_a == 0 else thin,
                    bottom=med if i_a == 2 else thin,
                    left=med if cc == 4 else thin,
                    right=med if cc == 6 else thin,
                ),
            )

    rem_r = bot_top + 2
    rem_pt = REMARKS_BOX_HEIGHT_MM * 2.83465
    ws.row_dimensions[rem_r].height = max(rem_pt, 56)

    ws.merge_cells(start_row=rem_r, start_column=1, end_row=rem_r, end_column=3)
    set_cell(
        rem_r,
        1,
        val=f"【備考】\n{est['remarks']}" if est["remarks"] else "【備考】",
        font=font_small,
        alignment=Alignment(horizontal="left", vertical="top", wrap_text=True),
    )
    for cc in range(1, 4):
        set_cell(
            rem_r,
            cc,
            border=Border(
                top=med,
                bottom=med,
                left=med if cc == 1 else thin,
                right=med if cc == 3 else thin,
            ),
        )

    tot_r = bot_top + 3
    ws.row_dimensions[tot_r].height = 24
    ws.merge_cells(start_row=tot_r, start_column=4, end_row=tot_r, end_column=5)
    set_cell(
        tot_r,
        4,
        val="見積合計金額",
        font=font_bold,
        fill=fill_soft,
        alignment=Alignment(horizontal="center", vertical="center"),
    )
    etot_n = parse_number(est["estimate_total"])
    set_cell(
        tot_r,
        6,
        val=(etot_n if etot_n is not None else est["estimate_total"]) if is_last_page else "（次頁）",
        font=font_total,
        fill=fill_soft,
        num_format="¥#,##0" if (is_last_page and isinstance(etot_n, (int, float))) else None,
        alignment=Alignment(horizontal="right", vertical="center"),
    )
    for cc in range(4, 7):
        set_cell(
            tot_r,
            cc,
            border=Border(
                top=med,
                bottom=med,
                left=med if cc == 4 else thin,
                right=med if cc == 6 else thin,
            ),
        )

    note_r = tot_r + 1
    ws.row_dimensions[note_r].height = 16
    ws.merge_cells(start_row=note_r, start_column=1, end_row=note_r, end_column=6)
    set_cell(
        note_r,
        1,
        val=TAX_NOTE_TEXT,
        font=font_bold,
        alignment=Alignment(horizontal="right", vertical="center"),
    )

    return note_r


def generate_estimate_excel_bytes(estimates: list[dict], company_info: dict) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "御見積書"
    ws.views.sheetView[0].showGridLines = True

    col_widths = {
        "A": 26,
        "B": 12,
        "C": 12,
        "D": 15,
        "E": 16,
        "F": 24,
    }
    for col_l, w in col_widths.items():
        ws.column_dimensions[col_l].width = w

    page_blocks = []
    for est in estimates:
        rows = est["details"]
        chunks = [
            rows[i : i + ROWS_PER_PAGE] for i in range(0, len(rows), ROWS_PER_PAGE)
        ] or [[]]
        total_pages = len(chunks)
        for p_idx, chunk in enumerate(chunks, start=1):
            page_blocks.append((est, chunk, p_idx, total_pages, p_idx == total_pages))

    curr_row = 1
    total_sheets = max(1, len(page_blocks))

    for idx_b, (est, chunk, p_idx, total_pages, is_last_p) in enumerate(page_blocks):
        end_r = build_estimate_excel_block(
            ws=ws,
            start_row=curr_row,
            est=est,
            company_info=company_info,
            page_idx=p_idx,
            total_pages=total_pages,
            page_rows=chunk,
            is_last_page=is_last_p,
        )
        if idx_b < len(page_blocks) - 1:
            ws.row_breaks.append(Break(id=end_r))
            curr_row = end_r + 1
        else:
            curr_row = end_r

    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = total_sheets
    ws.print_area = f"A1:F{curr_row}"
    ws.page_margins = PageMargins(
        left=0.35, right=0.35, top=0.35, bottom=0.35, header=0.1, footer=0.1
    )

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue()


# ==========================================
# 7. メイン UI（デバッグ情報＋見積番号検索）
# ==========================================
def main():
    if not check_password():
        return

    st.title("📑 見積書作成システム（A4縦・APPID: 51・デバッグ版）")

    if st.session_state.get("_reset_no_search", False):
        st.session_state["estimate_no_search"] = ""
        st.session_state["_reset_no_search"] = False

    qp_no = get_query_param_no()
    if "estimate_no_search" not in st.session_state:
        st.session_state["estimate_no_search"] = qp_no

    current_search_no = clean_val(st.session_state.get("estimate_no_search", ""))
    _, default_base_url, _ = _get_pocket_config()

    with st.sidebar:
        st.header("🔑 APIキー直接入力テスト（APPID: 51）")
        override_api_key = st.text_input(
            "APIキー直接入力（入力時は最優先）",
            value="",
            type="password",
            key="direct_pocket_api_key_51",
            placeholder="空欄なら Secrets を使用",
        ).strip()
        override_base_url = st.text_input(
            "ベースURL（必要時のみ変更）",
            value=default_base_url,
            key="direct_pocket_base_url_51",
        ).strip()

        bypass_cache = st.checkbox("キャッシュを使わず毎回API取得", value=False)
        if st.button("🔄 ＠ポケットから最新データ再取得", type="primary", use_container_width=True):
            st.cache_data.clear()
            st.rerun()

        st.divider()
        st.header("🔎 見積番号検索（field-2）")
        st.text_input(
            "見積番号を入力",
            key="estimate_no_search",
            placeholder="例：2026-001",
        )
        if qp_no:
            st.caption(f"URLパラメータ検出：`?no={qp_no}`")
        if st.button("検索クリア（全件表示）", use_container_width=True):
            st.session_state["_reset_no_search"] = True
            st.rerun()

        st.divider()
        st.header("🏢 見積作成者（右上配置）")
        comp_name = st.text_input("会社名", value=DEFAULT_COMPANY_INFO["name"])
        comp_zip = st.text_input("郵便番号", value=DEFAULT_COMPANY_INFO["zip"])
        comp_addr = st.text_input("住所", value=DEFAULT_COMPANY_INFO["address"])
        comp_tel = st.text_input("電話番号", value=DEFAULT_COMPANY_INFO["tel"])

    company_info = {
        "name": comp_name,
        "zip": comp_zip,
        "address": comp_addr,
        "tel": comp_tel,
    }

    try:
        with st.spinner("＠ポケット（APPID: 51）から見積データを取得中..."):
            (
                all_estimates,
                used_query,
                hit_limit,
                status_info,
                key_source,
            ) = fetch_estimate_records(
                override_api_key=override_api_key,
                override_base_url=override_base_url,
                target_no=current_search_no,
                max_records=MAX_QUERY_RECORDS,
                bypass_cache=bypass_cache,
            )
    except Exception as e:
        st.error(f"データ取得に失敗しました：{e}")
        return

    with st.expander("🛠️ デバッグ情報（API取得状態・クエリ・認証元）", expanded=True):
        st.write(
            {
                "取得件数": len(all_estimates),
                "実行クエリ": used_query or "—",
                "取得上限到達(1000件)": hit_limit,
                "認証キー元": key_source,
                "最終API確認": status_info or "—",
            }
        )

    if not all_estimates:
        st.warning(
            f"APPID: 51 から取得できる見積レコードがありません。（最終確認：{status_info or '応答なし'}）"
        )
        return

    # 見積番号検索
    st.markdown("### 📋 見積番号検索・レコード選択")
    col_s1, col_s2 = st.columns([2, 3])
    with col_s1:
        st.text_input(
            "見積番号（field-2）で検索（空欄＝全件）",
            value=current_search_no,
            key="main_estimate_no_input",
            placeholder="見積番号を入力",
            on_change=_sync_main_search_input,
        )

    active_search_no = clean_val(st.session_state.get("estimate_no_search", ""))
    selectable_estimates, match_mode = search_by_estimate_no(all_estimates, active_search_no)

    if active_search_no:
        if match_mode == "exact":
            st.success(f"見積番号「{active_search_no}」に完全一致：{len(selectable_estimates)} 件")
        elif match_mode == "partial":
            st.info(
                f"完全一致は0件でしたが、部分一致で {len(selectable_estimates)} 件見つかりました（検索語：「{active_search_no}」）。"
            )
        else:
            st.warning(
                f"見積番号（field-2）に「{active_search_no}」と一致するレコードが見つかりませんでした。取得済み {len(all_estimates)} 件から選択できます。"
            )

    labels = [e["display_label"] for e in selectable_estimates]
    with col_s2:
        sel_idx = st.selectbox(
            "対象の見積データを選択",
            options=list(range(len(selectable_estimates))),
            format_func=lambda idx: labels[idx],
        )

    selected_est = selectable_estimates[sel_idx]

    with st.expander("🔎 選択レコードの生キー一覧・生JSONを確認", expanded=False):
        st.write("**キー一覧:**", selected_est.get("raw_keys", []))
        st.json(selected_est.get("raw_record", {}))

    output_scope = st.radio(
        "出力対象（PDF / Excel）",
        ["選択した1件のみ", f"表示中の {len(selectable_estimates)} 件を一括出力"],
        horizontal=True,
    )
    target_estimates = (
        [selected_est] if output_scope.startswith("選択した1件のみ") else selectable_estimates
    )

    # プレビュー表示
    st.divider()
    st.subheader("🖥️ プレビュー確認")

    top_l, top_r = st.columns([3, 2])
    with top_l:
        st.markdown(f"**見積番号（field-2）：** {selected_est['estimate_no'] or '—'}")
        st.markdown(f"**顧客名（field-4）：** {selected_est['customer']} 御中")
        st.markdown(
            f"**担当者様（field-45）：** {selected_est['contact'] or '—'}"
            + (" 様" if selected_est["contact"] else "")
        )
        st.markdown(f"**見積日（field-1）：** {selected_est['estimate_date'] or '—'}")
        st.markdown(f"**書名①（field-6）：** {selected_est['title1'] or '—'}")
        st.markdown(f"**書名②（field-7）：** {selected_est['title2'] or '—'}")
    with top_r:
        st.markdown(f"**会社名（右上配置）：** {company_info['name']}")
        st.caption(
            f"{company_info['zip']} {company_info['address']} {company_info['tel']}"
        )
        if selected_est["detail_url"]:
            st.markdown(f"[＠ポケット詳細画面を開く]({selected_est['detail_url']})")

    s_cols = st.columns(5)
    s_cols[0].metric("判型（field-11）", selected_est["spec_format"] or "—")
    s_cols[1].metric("品種（field-9）", selected_est["spec_kind"] or "—")
    s_cols[2].metric("綴方（field-13）", selected_est["spec_binding"] or "—")
    s_cols[3].metric("部数（field-14）", selected_est["spec_copies"] or "—")
    s_cols[4].metric("総頁数（field-15）", selected_est["spec_pages"] or "—")

    total_detail_rows = len(selected_est["details"])
    est_pages = max(1, (total_detail_rows + ROWS_PER_PAGE - 1) // ROWS_PER_PAGE)
    st.caption(
        f"明細行数（field-16）：{total_detail_rows} 行（1ページ18行・高さ8mm ／ 想定 {est_pages} ページ）"
    )

    if selected_est["details"]:
        st.dataframe(
            [
                {
                    "項目（field-16_3）": r["item"],
                    "頁数（field-16_4）": r["pages"],
                    "台数（field-16_5）": r["forms"],
                    "単価（field-16_6）": r["unit_price"],
                    "金額（field-16_7）": r["amount"],
                    "摘要（field-16_9）": r["note"],
                }
                for r in selected_est["details"]
            ],
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.info("明細テーブル（field-16）の行データはありません。")

    b1, b2, b3 = st.columns(3)
    b1.metric(
        "1冊単価（field-33）",
        fmt_num_or_raw(selected_est["unit_book_price"], "¥") or "—",
    )
    b2.metric(
        "見積金額（field-35）",
        fmt_num_or_raw(selected_est["estimate_amount"], "¥") or "—",
    )
    b3.metric(
        "見積合計金額（field-37）",
        fmt_num_or_raw(selected_est["estimate_total"], "¥") or "—",
    )

    st.caption(TAX_NOTE_TEXT)
    st.markdown("**追加項目（①〜③）：**")
    st.write(
        [
            {"区分": f"追加項目{k}", "項目名": n, "金額": fmt_num_or_raw(a, "¥")}
            for k, (n, a) in zip(["①", "②", "③"], selected_est["add_items"])
            if n or a
        ]
        or "追加項目の入力はありません。"
    )
    st.markdown("**備考（field-38・帳票高さ3cm）：**")
    st.text(selected_est["remarks"] or "—")

    # PDF / Excel ダウンロード
    st.divider()
    no_tag = selected_est["estimate_no"] or selected_est["record_id"] or "data"
    safe_name = (
        f"御見積書_{no_tag}_{selected_est['customer']}"
        if len(target_estimates) == 1
        else f"御見積書_一括_{len(target_estimates)}件_{date.today().strftime('%Y%m%d')}"
    ).replace("/", "_").replace("\\", "_")

    dl1, dl2 = st.columns(2)
    with dl1:
        pdf_bytes = generate_estimate_pdf_bytes(target_estimates, company_info)
        st.download_button(
            label=f"📕 見積書 PDF をダウンロード（{len(target_estimates)} 件・A4縦）",
            data=pdf_bytes,
            file_name=f"{safe_name}.pdf",
            mime="application/pdf",
            use_container_width=True,
            type="primary",
        )
    with dl2:
        xlsx_bytes = generate_estimate_excel_bytes(target_estimates, company_info)
        st.download_button(
            label=f"📗 見積書 Excel をダウンロード（{len(target_estimates)} 件・A4縦）",
            data=xlsx_bytes,
            file_name=f"{safe_name}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )


if __name__ == "__main__":
    main()