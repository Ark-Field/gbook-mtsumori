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
# 1. ページ基本設定・定数（APPID: 48 準拠のシークレット読込）
# ==========================================
st.set_page_config(page_title="見積書作成システム（APPID: 51）", layout="wide")

APP_ID = 51
DEFAULT_SEARCH_NO = "260920"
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

# 帳票フィールド定義（APPID: 51 実JSON準拠）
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
D_AMOUNT_ALT_FIELD = "field-16_8"    # 金額（予備・代替）
D_NOTE_FIELD = "field-16_9"          # 摘要

UNIT_BOOK_PRICE_FIELD = "field-33"   # 1冊単価
ESTIMATE_AMOUNT_FIELD = "field-35"   # 見積金額（1冊単価×部数）
ESTIMATE_AMOUNT_ALT1 = "field-43"    # 金額候補①
ESTIMATE_AMOUNT_ALT2 = "field-44"    # 金額候補②

ADD1_NAME_FIELD = "field-18"         # 追加項目①
ADD1_AMT_FIELD = "field-19"          # 追加項目① 金額
ADD2_NAME_FIELD = "field-20"         # 追加項目②
ADD2_AMT_FIELD = "field-21"          # 追加項目② 金額
ADD3_NAME_FIELD = "field-22"         # 追加項目③
ADD3_AMT_FIELD = "field-23"          # 追加項目③ 金額

ESTIMATE_TOTAL_FIELD = "field-37"    # 見積合計金額
REMARKS_FIELD = "field-38"           # 備考

ROWS_PER_PAGE = 18
DETAIL_ROW_HEIGHT_MM = 7.6
REMARKS_BOX_HEIGHT_MM = 30.0
TAX_NOTE_TEXT = "税別※消費税は含まれておりません"

DEFAULT_COMPANY_INFO = {
    "name": "株式会社 ジーブック",
    "zip": "〒000-0000",
    "address": "埼玉県入間郡三芳町北永井144-1",
    "tel": "TEL 049-259-9701",
}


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
# 3. パスワード認証（PW: gbook）
# ==========================================
def check_password():
    if st.session_state.get("authenticated", False):
        return True

    st.title("🔒 見積書作成システム（APPID: 51）")
    pw = st.text_input("パスワードを入力してください", type="password")
    if st.button("ログイン"):
        correct_pw = st.secrets.get("APP_PASSWORD", "gbook")
        if pw == correct_pw:
            st.session_state["authenticated"] = True
            st.rerun()
        else:
            st.error("パスワードが正しくありません。")
    return False


# ==========================================
# 4. ＠ポケット API 連携（field-2 直接絞り込み・前後5件抽出）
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


def calc_detail_totals(rows: list[dict]) -> dict:
    """明細行の頁数・台数・金額の合計を算出する。"""
    pages_sum = 0.0
    forms_sum = 0.0
    amount_sum = 0.0
    has_pages = False
    has_forms = False
    has_amount = False

    for r in rows:
        p = parse_number(r.get("pages", ""))
        if isinstance(p, (int, float)):
            pages_sum += float(p)
            has_pages = True

        f = parse_number(r.get("forms", ""))
        if isinstance(f, (int, float)):
            forms_sum += float(f)
            has_forms = True

        a = parse_number(r.get("amount", ""))
        if isinstance(a, (int, float)):
            amount_sum += float(a)
            has_amount = True

    def _normalize_sum(val: float, has_any: bool):
        if not has_any:
            return None
        return int(val) if float(val).is_integer() else round(val, 2)

    return {
        "pages": _normalize_sum(pages_sum, has_pages),
        "forms": _normalize_sum(forms_sum, has_forms),
        "amount": _normalize_sum(amount_sum, has_amount),
    }


def _pick_first_nonzero_or_present(*candidates) -> str:
    first_non_empty = ""
    for cand in candidates:
        s = clean_val(cand)
        if not s:
            continue
        if not first_non_empty:
            first_non_empty = s
        n = parse_number(s)
        if isinstance(n, (int, float)) and n > 0:
            return s
    return first_non_empty


def extract_record_id(item: dict, rec_body: dict) -> str:
    for src in (rec_body, item):
        if not isinstance(src, dict):
            continue
        for key in ("Id", "id", "recordId", "record_id", "$id", "uniqueId"):
            val = clean_val(src.get(key))
            if val:
                return val
    return ""


def extract_order_numeric(order_str: str) -> int | None:
    digits = "".join(ch for ch in clean_val(order_str) if ch.isdigit())
    return int(digits) if digits else None


def sort_key_estimate_no(rec: dict):
    raw = clean_val(rec.get(ESTIMATE_NO_FIELD, ""))
    num = extract_order_numeric(raw)
    rec_id_str = clean_val(rec.get("_recordId", ""))
    rec_id = int(rec_id_str) if rec_id_str.isdigit() else 0
    return (num if num is not None else -1, raw, rec_id)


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


def _run_query(url: str, headers: dict, query_str: str) -> list[dict]:
    resp = requests.get(url, headers=headers, params={"query": query_str}, timeout=20)
    if resp.status_code == 200:
        try:
            return _parse_response_records(resp.json())
        except Exception:
            return []
    return []


@st.cache_data(ttl=60, show_spinner=False)
def search_surrounding_estimates(target_no: str, window: int = DEFAULT_WINDOW) -> tuple[list[dict], int]:
    """
    field-2（見積番号）で直接絞り込み、対象レコードの前後 window 件を抽出して降順で返す。
    空欄の場合は最新順（order by Id desc）で返す。
    """
    if not POCKET_API_KEY:
        raise RuntimeError("Secrets に [pocket] api_key（または ATPOCKET_API_TOKEN）が設定されていません。")

    url = f"{POCKET_BASE_URL}/api/apps/{APP_ID}/records"
    headers = {
        "X-At-Pocket-API-Key": POCKET_API_KEY,
        "Accept": "application/json",
    }

    q_clean = clean_val(target_no)

    if not q_clean:
        latest = _run_query(url, headers, f"order by Id desc limit {max(20, window * 2 + 1)} offset 0")
        if not latest:
            latest = _run_query(url, headers, f"limit {max(20, window * 2 + 1)} offset 0")
        return latest, 0

    target_num = extract_order_numeric(q_clean)
    candidates: list[dict] = []

    exact_queries = [f'{ESTIMATE_NO_FIELD} = "{q_clean}"']
    if target_num is not None:
        exact_queries.append(f"{ESTIMATE_NO_FIELD} = {target_num}")
        exact_queries.append(f'{ESTIMATE_NO_FIELD} = "{target_num}"')

    for eq in exact_queries:
        found = _run_query(url, headers, f"{eq} limit 20 offset 0")
        if found:
            candidates.extend(found)
            break

    if candidates and target_num is not None:
        span = max(20, window * 4)
        low_n = max(0, target_num - span)
        high_n = target_num + span
        range_queries = [
            f"{ESTIMATE_NO_FIELD} >= {low_n} and {ESTIMATE_NO_FIELD} <= {high_n} order by {ESTIMATE_NO_FIELD} desc limit 100 offset 0",
            f"{ESTIMATE_NO_FIELD} >= {low_n} and {ESTIMATE_NO_FIELD} <= {high_n} limit 100 offset 0",
            f'{ESTIMATE_NO_FIELD} >= "{low_n}" and {ESTIMATE_NO_FIELD} <= "{high_n}" limit 100 offset 0',
        ]
        for rq in range_queries:
            more = _run_query(url, headers, rq)
            if more:
                candidates.extend(more)
                break

    if not candidates:
        candidates = _run_query(url, headers, "order by Id desc limit 100 offset 0")
        if not candidates:
            candidates = _run_query(url, headers, "limit 100 offset 0")

    seen = set()
    unique_recs: list[dict] = []
    for r in candidates:
        key = r.get("_recordId") or clean_val(r.get(ESTIMATE_NO_FIELD, ""))
        if not key or key in seen:
            continue
        seen.add(key)
        unique_recs.append(r)

    if not unique_recs:
        return [], 0

    unique_recs.sort(key=sort_key_estimate_no, reverse=True)

    center_idx = None
    for idx, r in enumerate(unique_recs):
        if clean_val(r.get(ESTIMATE_NO_FIELD, "")) == q_clean:
            center_idx = idx
            break

    if center_idx is None and target_num is not None:
        for idx, r in enumerate(unique_recs):
            if extract_order_numeric(r.get(ESTIMATE_NO_FIELD, "")) == target_num:
                center_idx = idx
                break

    if center_idx is None:
        q_low = q_clean.lower()
        for idx, r in enumerate(unique_recs):
            if q_low in clean_val(r.get(ESTIMATE_NO_FIELD, "")).lower():
                center_idx = idx
                break

    if center_idx is None:
        return [], 0

    start_idx = max(0, center_idx - window)
    end_idx = min(len(unique_recs), center_idx + window + 1)
    sliced = unique_recs[start_idx:end_idx]
    default_selected = center_idx - start_idx
    return sliced, default_selected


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
            amt_val = _pick_first_nonzero_or_present(
                r_body.get(D_AMOUNT_FIELD, ""),
                r_body.get(D_AMOUNT_ALT_FIELD, ""),
            )
            rows.append(
                {
                    "item": clean_val(r_body.get(D_ITEM_FIELD, "")),
                    "pages": clean_val(r_body.get(D_PAGES_FIELD, "")),
                    "forms": clean_val(r_body.get(D_FORMS_FIELD, "")),
                    "unit_price": clean_val(r_body.get(D_UNIT_PRICE_FIELD, "")),
                    "amount": amt_val,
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
    detail_totals = calc_detail_totals(details)

    unit_book_price = clean_val(rec.get(UNIT_BOOK_PRICE_FIELD, ""))
    estimate_amount = _pick_first_nonzero_or_present(
        rec.get(ESTIMATE_AMOUNT_FIELD, ""),
        rec.get(ESTIMATE_AMOUNT_ALT1, ""),
        rec.get(ESTIMATE_AMOUNT_ALT2, ""),
    )

    add_items = [
        (clean_val(rec.get(ADD1_NAME_FIELD, "")), clean_val(rec.get(ADD1_AMT_FIELD, ""))),
        (clean_val(rec.get(ADD2_NAME_FIELD, "")), clean_val(rec.get(ADD2_AMT_FIELD, ""))),
        (clean_val(rec.get(ADD3_NAME_FIELD, "")), clean_val(rec.get(ADD3_AMT_FIELD, ""))),
    ]

    estimate_total = _pick_first_nonzero_or_present(
        rec.get(ESTIMATE_TOTAL_FIELD, ""),
        rec.get(ESTIMATE_AMOUNT_ALT1, ""),
        rec.get(ESTIMATE_AMOUNT_ALT2, ""),
        rec.get(ESTIMATE_AMOUNT_FIELD, ""),
    )
    remarks = clean_val(rec.get(REMARKS_FIELD, ""))

    return {
        "record_id": rec_id,
        "estimate_no": estimate_no,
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
        "detail_totals": detail_totals,
        "unit_book_price": unit_book_price,
        "estimate_amount": estimate_amount,
        "add_items": add_items,
        "estimate_total": estimate_total,
        "remarks": remarks,
    }


# ==========================================
# 5. PDF 生成（ReportLab：全テキスト黒 ink・明細下に頁数/台数/金額合計・次ページ繰越・備考3cm）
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

    c.setFillColor(ink)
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
    c.setFillColor(ink)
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

        c.setFillColor(ink)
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

        c.setFillColor(ink)
        c.setFont(BOLD_FONT_NAME, 7.2)
        c.drawCentredString(sx + sw / 2, spec_top - sh_hdr + 1.2 * mm, s_lbl)

        c.setFillColor(ink)
        c.setFont(BOLD_FONT_NAME, 8.2)
        c.drawCentredString(sx + sw / 2, spec_top - spec_h + 2.0 * mm, s_val[:20])
        sx += sw

    tbl_top = spec_top - spec_h - 2.2 * mm
    tbl_hdr_h = 5.8 * mm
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
            c.setFont(FONT_NAME, 7.9)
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
            c.setFont(BOLD_FONT_NAME, 8.0)
            c.drawRightString(
                col_x[4] + d_cols[4][1] - 2.0 * mm, mid_y, fmt_num_or_raw(dr["amount"])
            )
            c.setFont(FONT_NAME, 7.5)
            c.drawString(col_x[5] + 2.0 * mm, mid_y, dr["note"][:24])

        curr_y = y_bot

    # 明細テーブル直下：頁数・台数・金額の合計行（全テキスト黒 ink）
    sum_row_h = 6.2 * mm
    sum_y_bot = curr_y - sum_row_h
    c.setFillColor(soft_blue)
    c.rect(margin_x, sum_y_bot, usable_w, sum_row_h, fill=1, stroke=0)
    c.setStrokeColor(navy)
    c.setLineWidth(0.8)
    c.rect(margin_x, sum_y_bot, usable_w, sum_row_h)

    c.setStrokeColor(slate_line)
    c.setLineWidth(0.4)
    for i in range(1, len(d_cols)):
        c.line(col_x[i], curr_y, col_x[i], sum_y_bot)

    dtot = est.get("detail_totals", {})
    mid_sum_y = sum_y_bot + (sum_row_h - 2.6 * mm) / 2
    c.setFillColor(ink)
    c.setFont(BOLD_FONT_NAME, 7.8)
    c.drawRightString(col_x[1] - 2.0 * mm, mid_sum_y, "明細合計")

    if is_last_page:
        p_txt = fmt_num_or_raw(dtot.get("pages")) if dtot.get("pages") is not None else "—"
        f_txt = fmt_num_or_raw(dtot.get("forms")) if dtot.get("forms") is not None else "—"
        a_txt = fmt_num_or_raw(dtot.get("amount")) if dtot.get("amount") is not None else "—"
    else:
        p_txt = "（次頁）"
        f_txt = "（次頁）"
        a_txt = "（次頁）"

    c.drawRightString(col_x[1] + d_cols[1][1] - 2.0 * mm, mid_sum_y, p_txt)
    c.drawRightString(col_x[2] + d_cols[2][1] - 2.0 * mm, mid_sum_y, f_txt)
    c.drawRightString(col_x[4] + d_cols[4][1] - 2.0 * mm, mid_sum_y, a_txt)

    curr_y = sum_y_bot

    bot_area_top = curr_y - 2.2 * mm
    left_w = 104 * mm
    right_w = usable_w - left_w - 3 * mm
    right_x = margin_x + left_w + 3 * mm

    sub_box_h = 11.5 * mm
    sub_y_bot = bot_area_top - sub_box_h
    c.setFillColor(soft_blue)
    c.rect(margin_x, sub_y_bot, left_w, sub_box_h, fill=1, stroke=0)
    c.setStrokeColor(navy)
    c.setLineWidth(0.7)
    c.rect(margin_x, sub_y_bot, left_w, sub_box_h)
    c.line(margin_x + left_w / 2, bot_area_top, margin_x + left_w / 2, sub_y_bot)

    c.setFillColor(ink)
    c.setFont(BOLD_FONT_NAME, 7.3)
    c.drawString(margin_x + 2.0 * mm, bot_area_top - 3.6 * mm, "小計 単価（1冊単価）")
    c.drawString(
        margin_x + left_w / 2 + 2.0 * mm,
        bot_area_top - 3.6 * mm,
        "1冊単価×部数＝見積金額",
    )

    c.setFillColor(ink)
    c.setFont(BOLD_FONT_NAME, 9.2)
    c.drawRightString(
        margin_x + left_w / 2 - 2.5 * mm,
        sub_y_bot + 2.0 * mm,
        fmt_num_or_raw(est["unit_book_price"], "¥") if is_last_page else "（次頁）",
    )
    c.drawRightString(
        margin_x + left_w - 2.5 * mm,
        sub_y_bot + 2.0 * mm,
        fmt_num_or_raw(est["estimate_amount"], "¥") if is_last_page else "（次頁）",
    )

    # 備考欄（文字色：黒 ink）
    rem_h = REMARKS_BOX_HEIGHT_MM * mm
    rem_y_bot = sub_y_bot - 1.8 * mm - rem_h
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

    c.setFillColor(ink)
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

    # 追加項目①〜③（文字色：黒 ink）
    add_labels = ["追加項目①", "追加項目②", "追加項目③"]
    add_row_h = 6.8 * mm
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

        c.setFillColor(ink)
        c.setFont(BOLD_FONT_NAME, 7.2)
        c.drawString(right_x + 1.5 * mm, y_b + 4.2 * mm, add_labels[i_a])
        c.setFont(FONT_NAME, 7.6)
        c.drawString(right_x + 1.5 * mm, y_b + 1.1 * mm, a_name[:22])

        c.setFont(BOLD_FONT_NAME, 8.2)
        c.drawRightString(
            right_x + right_w - 2.0 * mm,
            y_b + 2.1 * mm,
            fmt_num_or_raw(a_amt, "¥") if is_last_page else "—",
        )
        r_curr_y = y_b

    tot_h = 12.0 * mm
    tot_y_bot = r_curr_y - 1.5 * mm - tot_h
    c.setFillColor(soft_blue)
    c.rect(right_x, tot_y_bot, right_w, tot_h, fill=1, stroke=0)
    c.setStrokeColor(navy)
    c.setLineWidth(1.0)
    c.rect(right_x, tot_y_bot, right_w, tot_h)

    c.setFillColor(ink)
    c.setFont(BOLD_FONT_NAME, 8.2)
    c.drawString(right_x + 2.5 * mm, tot_y_bot + tot_h - 4.0 * mm, "見積合計金額")

    c.setFont(BOLD_FONT_NAME, 12.0)
    c.drawRightString(
        right_x + right_w - 2.5 * mm,
        tot_y_bot + 2.0 * mm,
        fmt_num_or_raw(est["estimate_total"], "¥") if is_last_page else "（次頁）",
    )

    c.setFillColor(ink)
    c.setFont(BOLD_FONT_NAME, 7.8)
    c.drawRightString(right_x + right_w, tot_y_bot - 4.0 * mm, TAX_NOTE_TEXT)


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
# 6. Excel 生成（OpenPyXL：A4縦・明細下に頁数/台数/金額合計・次ページ繰越・備考3cm）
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
    font_black_bold = Font(name="Meiryo UI", size=8.5, bold=True, color="0F172A")
    font_reg = Font(name="Meiryo UI", size=8.5, bold=False, color="0F172A")
    font_small = Font(name="Meiryo UI", size=7.8, bold=False, color="0F172A")
    font_total = Font(name="Meiryo UI", size=11, bold=True, color="1E3A8A")
    font_hdr_w = Font(name="Meiryo UI", size=8.5, bold=True, color="FFFFFF")

    fill_hdr = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    fill_soft = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

    thin = Side(border_style="thin", color="64748B")
    med = Side(border_style="medium", color="1E3A8A")

    def set_cell(r_i, c_i, val=None, font=None, fill=None, border=None, alignment=None, num_format=None):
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
    set_cell(r, 1, val="御 見 積 書", font=font_title, alignment=Alignment(horizontal="center", vertical="center"))
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
    set_cell(
        r, 4,
        val=f"見積No：{est['estimate_no'] or '—'} 見積日：{est['estimate_date'] or '—'} (Page {page_idx}/{total_pages})",
        font=font_bold, alignment=Alignment(horizontal="right", vertical="center"),
    )
    ws.row_dimensions[r].height = 24

    r2, r3, r4 = r + 1, r + 2, r + 3
    ws.row_dimensions[r2].height = 20
    ws.row_dimensions[r3].height = 17
    ws.row_dimensions[r4].height = 17

    ws.merge_cells(start_row=r2, start_column=1, end_row=r2, end_column=3)
    set_cell(r2, 1, val=f"{est['customer']}  御中", font=font_cust, alignment=Alignment(horizontal="left", vertical="center"))
    for cc in range(1, 4):
        set_cell(r2, cc, border=Border(bottom=med))

    ws.merge_cells(start_row=r3, start_column=1, end_row=r3, end_column=3)
    set_cell(r3, 1, val=f"ご担当者様：{est['contact']} 様" if est["contact"] else "ご担当者様：", font=font_bold)
    ws.merge_cells(start_row=r4, start_column=1, end_row=r4, end_column=3)
    set_cell(r4, 1, val="下記の通り御見積申し上げます。", font=font_small)

    ws.merge_cells(start_row=r2, start_column=5, end_row=r2, end_column=6)
    set_cell(r2, 5, val=company_info["name"], font=font_bold)
    ws.merge_cells(start_row=r3, start_column=5, end_row=r3, end_column=6)
    set_cell(r3, 5, val=f"{company_info.get('zip', '')} {company_info.get('address', '')}".strip(), font=font_small)
    ws.merge_cells(start_row=r4, start_column=5, end_row=r4, end_column=6)
    set_cell(r4, 5, val=company_info.get("tel", ""), font=font_small)

    t1_r, t2_r = r4 + 1, r4 + 2
    ws.row_dimensions[t1_r].height = 19
    ws.row_dimensions[t2_r].height = 19

    for tr_idx, (t_lbl, t_val) in enumerate([("書名①", est["title1"]), ("書名②", est["title2"])]):
        rr = t1_r + tr_idx
        ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
        set_cell(rr, 1, val=t_lbl, font=font_bold, fill=fill_soft, alignment=Alignment(horizontal="center", vertical="center"))
        set_cell(rr, 2, val=t_val, font=font_bold, alignment=Alignment(horizontal="left", vertical="center"))
        for cc in range(1, 7):
            set_cell(rr, cc, border=Border(top=med if rr == t1_r else thin, bottom=med if rr == t2_r else thin, left=med if cc == 1 else thin, right=med if cc == 6 else thin))

    sp_lbl_r, sp_val_r = t2_r + 1, t2_r + 2
    ws.row_dimensions[sp_lbl_r].height = 14
    ws.row_dimensions[sp_val_r].height = 18
    ws.merge_cells(start_row=sp_lbl_r, start_column=5, end_row=sp_lbl_r, end_column=6)
    ws.merge_cells(start_row=sp_val_r, start_column=5, end_row=sp_val_r, end_column=6)

    for c_i, s_l, s_v in [(1, "判型", est["spec_format"]), (2, "品種", est["spec_kind"]), (3, "綴方", est["spec_binding"]), (4, "部数", est["spec_copies"]), (5, "総頁数", est["spec_pages"])]:
        set_cell(sp_lbl_r, c_i, val=s_l, font=font_bold, fill=fill_soft, alignment=Alignment(horizontal="center", vertical="center"))
        num_v = parse_number(s_v)
        set_cell(sp_val_r, c_i, val=num_v if num_v is not None else s_v, font=font_bold, num_format="#,##0" if isinstance(num_v, int) else ("#,##0.##" if isinstance(num_v, float) else None), alignment=Alignment(horizontal="center", vertical="center"))

    for rr in (sp_lbl_r, sp_val_r):
        for cc in range(1, 7):
            set_cell(rr, cc, border=Border(top=med if rr == sp_lbl_r else thin, bottom=med if rr == sp_val_r else thin, left=med if cc == 1 else thin, right=med if cc == 6 else thin))

    hdr_r = sp_val_r + 1
    ws.row_dimensions[hdr_r].height = 18
    for c_i, h_t in enumerate(["項目", "頁数", "台数", "単価", "金額", "摘要"], start=1):
        set_cell(hdr_r, c_i, val=h_t, font=font_hdr_w, fill=fill_hdr, alignment=Alignment(horizontal="center", vertical="center"), border=Border(top=med, bottom=med, left=med if c_i == 1 else thin, right=med if c_i == 6 else thin))

    detail_row_pt = DETAIL_ROW_HEIGHT_MM * 2.83465
    for idx_r in range(ROWS_PER_PAGE):
        rr = hdr_r + 1 + idx_r
        ws.row_dimensions[rr].height = detail_row_pt
        r_fill = fill_zebra if idx_r % 2 == 1 else None
        for cc in range(1, 7):
            set_cell(rr, cc, font=font_reg, fill=r_fill, border=Border(top=thin, bottom=thin, left=med if cc == 1 else thin, right=med if cc == 6 else thin))

        if idx_r < len(page_rows):
            dr = page_rows[idx_r]
            set_cell(rr, 1, val=dr["item"], font=font_reg, alignment=Alignment(horizontal="left", vertical="center"))
            for col_idx, key_n in [(2, "pages"), (3, "forms"), (4, "unit_price"), (5, "amount")]:
                nv = parse_number(dr[key_n])
                fmt_str = "#,##0" if isinstance(nv, int) else ("#,##0.##" if isinstance(nv, float) else None)
                set_cell(rr, col_idx, val=nv if nv is not None else dr[key_n], font=font_black_bold if col_idx == 5 else font_reg, num_format=fmt_str, alignment=Alignment(horizontal="right", vertical="center"))
            set_cell(rr, 6, val=dr["note"], font=font_small, alignment=Alignment(horizontal="left", vertical="center"))

    # 明細テーブル直下：頁数・台数・金額の合計行
    dtot_r = hdr_r + ROWS_PER_PAGE + 1
    ws.row_dimensions[dtot_r].height = 18
    dtot = est.get("detail_totals", {})
    for cc in range(1, 7):
        set_cell(
            dtot_r, cc,
            font=font_black_bold,
            fill=fill_soft,
            border=Border(top=thin, bottom=med, left=med if cc == 1 else thin, right=med if cc == 6 else thin),
        )
    set_cell(dtot_r, 1, val="明細合計", font=font_black_bold, fill=fill_soft, alignment=Alignment(horizontal="right", vertical="center"))

    for col_i, key_t in [(2, "pages"), (3, "forms"), (5, "amount")]:
        val_t = dtot.get(key_t)
        if is_last_page:
            fmt_t = "#,##0" if isinstance(val_t, int) else ("#,##0.##" if isinstance(val_t, float) else None)
            set_cell(dtot_r, col_i, val=val_t, font=font_black_bold, fill=fill_soft, num_format=fmt_t, alignment=Alignment(horizontal="right", vertical="center"))
        else:
            set_cell(dtot_r, col_i, val="（次頁）", font=font_black_bold, fill=fill_soft, alignment=Alignment(horizontal="right", vertical="center"))

    bot_top = dtot_r + 1
    ws.row_dimensions[bot_top].height = 14
    ws.row_dimensions[bot_top + 1].height = 18

    ws.merge_cells(start_row=bot_top, start_column=1, end_row=bot_top, end_column=2)
    ws.merge_cells(start_row=bot_top + 1, start_column=1, end_row=bot_top + 1, end_column=2)
    set_cell(bot_top, 1, val="小計 単価（1冊単価）", font=font_bold, fill=fill_soft, alignment=Alignment(horizontal="center", vertical="center"))
    set_cell(bot_top, 3, val="1冊単価×部数＝見積金額", font=font_bold, fill=fill_soft, alignment=Alignment(horizontal="center", vertical="center"))

    ubp_num = parse_number(est["unit_book_price"])
    eamt_num = parse_number(est["estimate_amount"])
    set_cell(bot_top + 1, 1, val=(ubp_num if ubp_num is not None else est["unit_book_price"]) if is_last_page else "（次頁）", font=font_black_bold, num_format="¥#,##0.##" if (is_last_page and isinstance(ubp_num, (int, float))) else None, alignment=Alignment(horizontal="right", vertical="center"))
    set_cell(bot_top + 1, 3, val=(eamt_num if eamt_num is not None else est["estimate_amount"]) if is_last_page else "（次頁）", font=font_black_bold, num_format="¥#,##0.##" if (is_last_page and isinstance(eamt_num, (int, float))) else None, alignment=Alignment(horizontal="right", vertical="center"))

    for rr in (bot_top, bot_top + 1):
        for cc in range(1, 4):
            set_cell(rr, cc, border=Border(top=med if rr == bot_top else thin, bottom=med if rr == bot_top + 1 else thin, left=med if cc == 1 else thin, right=med if cc == 3 else thin))

    # 追加項目①〜③（文字色：黒）
    for i_a, a_lbl in enumerate(["追加項目①", "追加項目②", "追加項目③"]):
        ar = bot_top + i_a
        ws.row_dimensions[ar].height = max(ws.row_dimensions[ar].height or 16, 18)
        ws.merge_cells(start_row=ar, start_column=4, end_row=ar, end_column=5)
        a_name, a_amt = est["add_items"][i_a]
        set_cell(ar, 4, val=f"{a_lbl}：{a_name}" if a_name else a_lbl, font=font_small)
        amt_n = parse_number(a_amt)
        set_cell(ar, 6, val=(amt_n if amt_n is not None else a_amt) if is_last_page else None, font=font_black_bold, num_format="¥#,##0.##" if (is_last_page and isinstance(amt_n, (int, float))) else None, alignment=Alignment(horizontal="right", vertical="center"))
        for cc in range(4, 7):
            set_cell(ar, cc, border=Border(top=med if i_a == 0 else thin, bottom=med if i_a == 2 else thin, left=med if cc == 4 else thin, right=med if cc == 6 else thin))

    # 備考（文字色：黒）
    rem_r = bot_top + 2
    ws.row_dimensions[rem_r].height = max(REMARKS_BOX_HEIGHT_MM * 2.83465, 56)
    ws.merge_cells(start_row=rem_r, start_column=1, end_row=rem_r, end_column=3)
    set_cell(rem_r, 1, val=f"【備考】\n{est['remarks']}" if est["remarks"] else "【備考】", font=font_small, alignment=Alignment(horizontal="left", vertical="top", wrap_text=True))
    for cc in range(1, 4):
        set_cell(rem_r, cc, border=Border(top=med, bottom=med, left=med if cc == 1 else thin, right=med if cc == 3 else thin))

    tot_r = bot_top + 3
    ws.row_dimensions[tot_r].height = 24
    ws.merge_cells(start_row=tot_r, start_column=4, end_row=tot_r, end_column=5)
    set_cell(tot_r, 4, val="見積合計金額", font=font_bold, fill=fill_soft, alignment=Alignment(horizontal="center", vertical="center"))
    etot_n = parse_number(est["estimate_total"])
    set_cell(tot_r, 6, val=(etot_n if etot_n is not None else est["estimate_total"]) if is_last_page else "（次頁）", font=font_total, fill=fill_soft, num_format="¥#,##0.##" if (is_last_page and isinstance(etot_n, (int, float))) else None, alignment=Alignment(horizontal="right", vertical="center"))
    for cc in range(4, 7):
        set_cell(tot_r, cc, border=Border(top=med, bottom=med, left=med if cc == 4 else thin, right=med if cc == 6 else thin))

    note_r = tot_r + 1
    ws.row_dimensions[note_r].height = 16
    ws.merge_cells(start_row=note_r, start_column=1, end_row=note_r, end_column=6)
    set_cell(note_r, 1, val=TAX_NOTE_TEXT, font=font_bold, alignment=Alignment(horizontal="right", vertical="center"))

    return note_r


def generate_estimate_excel_bytes(estimates: list[dict], company_info: dict) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "御見積書"
    ws.views.sheetView[0].showGridLines = True

    for col_l, w in {"A": 26, "B": 12, "C": 12, "D": 15, "E": 16, "F": 24}.items():
        ws.column_dimensions[col_l].width = w

    page_blocks = []
    for est in estimates:
        rows = est["details"]
        chunks = [rows[i : i + ROWS_PER_PAGE] for i in range(0, len(rows), ROWS_PER_PAGE)] or [[]]
        total_pages = len(chunks)
        for p_idx, chunk in enumerate(chunks, start=1):
            page_blocks.append((est, chunk, p_idx, total_pages, p_idx == total_pages))

    curr_row = 1
    total_sheets = max(1, len(page_blocks))
    for idx_b, (est, chunk, p_idx, total_pages, is_last_p) in enumerate(page_blocks):
        end_r = build_estimate_excel_block(ws, curr_row, est, company_info, p_idx, total_pages, chunk, is_last_p)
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
    ws.page_margins = PageMargins(left=0.35, right=0.35, top=0.35, bottom=0.35, header=0.1, footer=0.1)

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue()


# ==========================================
# 7. メイン UI（ヘッダー中心の簡潔プレビュー）
# ==========================================
def main():
    if not check_password():
        return

    st.title("📑 見積書作成システム（A4縦・APPID: 51）")

    url_no = st.query_params.get("no", "")

    with st.sidebar:
        st.header("🔍 見積検索（field-2 直接絞り込み）")
        estimate_query = st.text_input(
            "見積番号（field-2）を入力（前後5件を表示）",
            value=url_no if url_no else DEFAULT_SEARCH_NO,
            placeholder="例: 260920",
        )
        window_size = st.number_input(
            "前後表示件数（ウィンドウ）",
            min_value=1,
            max_value=30,
            value=DEFAULT_WINDOW,
            step=1,
        )
        if st.button("🔄 再検索（キャッシュ更新）", type="primary", use_container_width=True):
            st.cache_data.clear()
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
        with st.spinner("＠ポケット（APPID: 51）から対象レコードを検索中..."):
            filtered_records, default_idx = search_surrounding_estimates(
                target_no=estimate_query,
                window=int(window_size),
            )
    except Exception as e:
        st.error(f"データ取得に失敗しました：{e}")
        return

    if not filtered_records:
        st.warning(f"見積番号「{estimate_query}」およびその周辺のデータが見つかりませんでした。")
        return

    estimates = [normalize_estimate_record(r) for r in filtered_records]
    target_num = extract_order_numeric(estimate_query)

    options = []
    for est in estimates:
        is_exact = (
            (target_num is not None and extract_order_numeric(est["estimate_no"]) == target_num)
            or (est["estimate_no"] == estimate_query.strip())
        )
        marker = "★ " if is_exact else ""
        options.append(
            f"{marker}見積番号: {est['estimate_no'] or '-'} ｜ ID:{est['record_id'] or '-'} ｜ {est['customer']} ｜ {est['title1'] or est['title2']}"
        )

    selected_idx = st.selectbox(
        f"出力する見積データを選択（前後{int(window_size)}件・計 {len(estimates)} 件表示）",
        range(len(options)),
        index=min(default_idx, max(0, len(options) - 1)),
        format_func=lambda i: options[i],
    )
    selected_est = estimates[selected_idx]

    output_scope = st.radio(
        "出力対象（PDF / Excel）",
        ["選択した1件のみ", f"表示中の {len(estimates)} 件を一括出力"],
        horizontal=True,
    )
    target_estimates = [selected_est] if output_scope.startswith("選択した1件のみ") else estimates

    # プレビュー確認（ヘッダー中心）
    st.divider()
    head_col1, head_col2 = st.columns([4, 1.5])
    with head_col1:
        st.subheader("🖥️ プレビュー確認（ヘッダー）")
    with head_col2:
        if selected_est["detail_url"]:
            st.link_button("🔗 ＠ポケットで詳細を開く", selected_est["detail_url"], use_container_width=True)

    top_l, top_r = st.columns([3, 2])
    with top_l:
        st.markdown(f"**見積番号：** {selected_est['estimate_no'] or '—'} ｜ **見積日：** {selected_est['estimate_date'] or '—'}")
        st.markdown(f"**顧客名：** {selected_est['customer']} 御中 ｜ **ご担当者様：** {selected_est['contact'] or '—'}")
        st.markdown(f"**書名①：** {selected_est['title1'] or '—'} ｜ **書名②：** {selected_est['title2'] or '—'}")
    with top_r:
        st.markdown(f"**作成元：** {company_info['name']}")
        st.caption(f"{company_info['zip']} {company_info['address']} {company_info['tel']}")

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("部数 / 総頁", f"{selected_est['spec_copies'] or '—'} / {selected_est['spec_pages'] or '—'}")
    m2.metric("1冊単価", fmt_num_or_raw(selected_est["unit_book_price"], "¥") or "—")
    m3.metric("見積金額", fmt_num_or_raw(selected_est["estimate_amount"], "¥") or "—")
    m4.metric("見積合計金額", fmt_num_or_raw(selected_est["estimate_total"], "¥") or "—")
    st.caption(TAX_NOTE_TEXT)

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