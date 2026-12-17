import requests
import streamlit as st

st.set_page_config(page_title="APPID: 51 フィールド調査ツール", layout="wide")

APP_ID = 51
DEFAULT_POCKET_BASE_URL = "https://app070.at-pocket.com/arkf05_bb"
TARGET_KEYWORD_DEFAULT = "260920"


def _get_pocket_config() -> tuple[str, str, str]:
    api_key = ""
    base_url = DEFAULT_POCKET_BASE_URL
    source = "未設定"

    try:
        token_sec = st.secrets.get("ATPOCKET_API_TOKEN")
        if isinstance(token_sec, dict):
            api_key = str(
                token_sec.get("api_key")
                or token_sec.get("API_KEY")
                or token_sec.get("token")
                or ""
            ).strip()
            sec_base = str(
                token_sec.get("base_url") or token_sec.get("BASE_URL") or ""
            ).strip()
            if sec_base:
                base_url = sec_base
            if api_key:
                source = "Secrets:[ATPOCKET_API_TOKEN].api_key"
        elif token_sec:
            api_key = str(token_sec).strip()
            source = "Secrets:ATPOCKET_API_TOKEN"

        if not api_key:
            for k in ("POCKET_API_KEY_51", "ATPOCKET_API_TOKEN_51"):
                v = st.secrets.get(k)
                if isinstance(v, dict):
                    api_key = str(v.get("api_key") or v.get("token") or "").strip()
                elif v:
                    api_key = str(v).strip()
                if api_key:
                    source = f"Secrets:{k}"
                    break

        if not api_key and isinstance(st.secrets.get("pocket"), dict):
            p_sec = st.secrets["pocket"]
            for pk in ("api_key_51", "api_key", "API_KEY", "token"):
                if p_sec.get(pk):
                    api_key = str(p_sec.get(pk)).strip()
                    source = f"Secrets:[pocket].{pk}"
                    break

        if not api_key:
            for k in ("POCKET_API_KEY", "AT_POCKET_API_KEY"):
                if st.secrets.get(k):
                    api_key = str(st.secrets.get(k)).strip()
                    source = f"Secrets:{k}"
                    break

        if isinstance(st.secrets.get("pocket"), dict):
            b_from_sec = (
                st.secrets["pocket"].get("base_url")
                or st.secrets["pocket"].get("BASE_URL")
                or ""
            )
            if str(b_from_sec).strip():
                base_url = str(b_from_sec).strip()

        if st.secrets.get("ATPOCKET_BASE_URL"):
            base_url = str(st.secrets.get("ATPOCKET_BASE_URL")).strip()
    except Exception:
        pass

    return api_key, base_url.rstrip("/"), source


def check_password() -> bool:
    if st.session_state.get("auth_ok", False):
        return True
    st.title("🔒 APPID: 51 フィールド調査ツール")
    pw = st.text_input("パスワード", type="password")
    if st.button("ログイン"):
        try:
            correct_pw = st.secrets.get("APP_PASSWORD", "gbook")
        except Exception:
            correct_pw = "gbook"
        if pw == correct_pw:
            st.session_state["auth_ok"] = True
            st.rerun()
        else:
            st.error("パスワードが正しくありません。")
    return False


def _extract_raw_list(data) -> list:
    if isinstance(data, list):
        return data
    if isinstance(data, dict):
        for key in ("records", "Data", "Records", "items", "Items"):
            v = data.get(key)
            if isinstance(v, list):
                return v
    return []


def _flatten_records(data) -> list[dict]:
    raw_items = _extract_raw_list(data)
    out = []
    for item in raw_items:
        if not isinstance(item, dict):
            continue
        rec_body = item.get("record", {})
        if not isinstance(rec_body, dict):
            rec_body = {}
        merged = {**item, **rec_body}
        merged["_raw_item"] = item
        out.append(merged)
    return out


def _stringify_val(val) -> str:
    if val is None:
        return ""
    if isinstance(val, (dict, list)):
        import json

        return json.dumps(val, ensure_ascii=False)
    return str(val)


@st.cache_data(ttl=30, show_spinner=False)
def fetch_latest_records(
    api_key: str, base_url: str, app_id: int, max_records: int
) -> tuple[list[dict], str, str]:
    if not api_key:
        raise RuntimeError("APIキーが Secrets から取得できませんでした。")

    url = f"{base_url.rstrip('/')}/api/apps/{app_id}/records"
    headers = {
        "X-At-Pocket-API-Key": api_key,
        "Accept": "application/json",
    }

    order_candidates = [
        "order by Id desc",
        "order by recordId desc",
        "order by field-1 desc",
        "order by createdAt desc",
        "",
    ]

    used_order = ""
    first_batch: list[dict] = []
    last_info = ""

    for ord_q in order_candidates:
        q = f"{ord_q} limit 100 offset 0".strip()
        resp = requests.get(url, headers=headers, params={"query": q}, timeout=25)
        snippet = resp.text[:200].replace("\n", " ") if resp.text else ""
        last_info = f"HTTP {resp.status_code} | query='{q}' | {snippet}"
        if resp.status_code == 200:
            try:
                payload = resp.json()
            except Exception:
                payload = {}
            batch = _flatten_records(payload)
            if batch:
                used_order = ord_q
                first_batch = batch
                break

    if not first_batch:
        return [], used_order, last_info

    collected: list[dict] = []
    limit = 100
    offset = 0
    current_batch = first_batch

    while len(collected) < max_records:
        if offset > 0:
            q = f"{used_order} limit {limit} offset {offset}".strip()
            resp = requests.get(url, headers=headers, params={"query": q}, timeout=25)
            if resp.status_code != 200:
                break
            try:
                payload = resp.json()
            except Exception:
                break
            current_batch = _flatten_records(payload)

        if not current_batch:
            break

        for r in current_batch:
            collected.append(r)
            if len(collected) >= max_records:
                break

        if len(collected) >= max_records or len(current_batch) < limit:
            break

        offset += limit

    return collected[:max_records], used_order, last_info


def find_matching_fields(rec: dict, keyword: str) -> list[tuple[str, str, str]]:
    kw = keyword.strip()
    if not kw:
        return []
    hits = []
    for k, v in rec.items():
        if k.startswith("_"):
            continue
        s = _stringify_val(v)
        if kw in s:
            match_type = "完全一致" if s.strip() == kw else "部分一致"
            hits.append((k, match_type, s))
    return hits


def main():
    if not check_password():
        return

    st.title("🔍 APPID: 51 フィールド調査ツール（260920 特定用）")

    api_key, base_url, key_src = _get_pocket_config()

    with st.sidebar:
        st.header("検索・取得設定")
        keyword = st.text_input("探す値（見積番号など）", value=TARGET_KEYWORD_DEFAULT)
        max_recs = st.number_input(
            "最大取得件数（1〜1000）",
            min_value=1,
            max_value=1000,
            value=200,
            step=50,
        )
        only_matched = st.checkbox("キーワードを含むレコードだけ表示", value=False)
        if st.button("🔄 再取得（キャッシュクリア）", type="primary", use_container_width=True):
            st.cache_data.clear()
            st.rerun()

    st.caption(
        f"Base URL: `{base_url}` ／ App ID: `{APP_ID}` ／ APIキー元: `{key_src}` ／ APIキー設定: `{'あり' if api_key else 'なし'}`"
    )

    try:
        with st.spinner("レコードを取得中..."):
            records, used_order, last_info = fetch_latest_records(
                api_key=api_key,
                base_url=base_url,
                app_id=APP_ID,
                max_records=int(max_recs),
            )
    except Exception as e:
        st.error(f"取得エラー：{e}")
        return

    st.info(
        f"取得件数：**{len(records)} 件** ／ 使用ソート：`{used_order or '（指定なし）'}` ／ 最終API確認：{last_info}"
    )

    if not records:
        st.warning("レコードが0件でした。APIキー権限・ベースURL・ソート順をご確認ください。")
        return

    # 全レコード横断でキーワード一致フィールドを集計
    matched_entries = []
    for idx, rec in enumerate(records):
        hits = find_matching_fields(rec, keyword)
        if hits:
            matched_entries.append((idx, rec, hits))

    st.markdown(f"### 🎯 「`{keyword}`」を含むレコードの検出結果：**{len(matched_entries)} 件**")
    if matched_entries:
        summary_rows = []
        for idx, rec, hits in matched_entries:
            rec_id = rec.get("recordId") or rec.get("Id") or rec.get("id") or f"index_{idx}"
            hit_keys = ", ".join(f"{k}({m})" for k, m, _ in hits)
            summary_rows.append(
                {
                    "取得順": idx,
                    "recordId": rec_id,
                    "一致フィールド": hit_keys,
                    "field-1": _stringify_val(rec.get("field-1", "")),
                    "field-2": _stringify_val(rec.get("field-2", "")),
                    "field-4": _stringify_val(rec.get("field-4", "")),
                }
            )
        st.dataframe(summary_rows, use_container_width=True, hide_index=True)
    else:
        st.warning(
            f"取得した {len(records)} 件の中には「{keyword}」が見つかりませんでした（1,000件より古いレコードにあるか、表記が異なる可能性があります）。"
        )

    # 表示対象レコードの選択
    if only_matched and matched_entries:
        display_pool = [(idx, rec) for idx, rec, _ in matched_entries]
    else:
        display_pool = list(enumerate(records))

    def _fmt_choice(item_tuple):
        i, r = item_tuple
        rid = r.get("recordId") or r.get("Id") or r.get("id") or ""
        f1 = _stringify_val(r.get("field-1", ""))
        f2 = _stringify_val(r.get("field-2", ""))
        f4 = _stringify_val(r.get("field-4", ""))
        mark = "★一致 " if find_matching_fields(r, keyword) else ""
        return f"{mark}[#{i}] ID:{rid} ／ field-2:{f2 or '—'} ／ field-1:{f1 or '—'} ／ field-4:{f4 or '—'}"

    chosen_idx, chosen_rec = st.selectbox(
        "詳細を確認するレコードを選択",
        options=display_pool,
        format_func=_fmt_choice,
    )

    st.markdown(f"### 📋 レコード `[#{chosen_idx}]` の全 `field-*` 一覧")
    rows = []
    for k in sorted(chosen_rec.keys()):
        if k.startswith("_"):
            continue
        v = chosen_rec[k]
        s_val = _stringify_val(v)
        is_hit = bool(keyword.strip() and keyword.strip() in s_val)
        rows.append(
            {
                "一致": "★" if is_hit else "",
                "キー名": k,
                "値": s_val,
                "型": type(v).__name__,
            }
        )

    st.dataframe(rows, use_container_width=True, hide_index=True)

    with st.expander("🧾 このレコードの生JSONを表示", expanded=False):
        st.json(chosen_rec.get("_raw_item", chosen_rec))


if __name__ == "__main__":
    main()