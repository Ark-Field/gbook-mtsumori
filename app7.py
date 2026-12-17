import json
import requests
import streamlit as st

st.set_page_config(page_title="APPID: 51 実データ格納構造ビューア", layout="wide")

APP_ID = 51
DEFAULT_BASE_URL = "https://app070.at-pocket.com/arkf05_bb"


def _get_pocket_config() -> tuple[str, str, str]:
    api_key = ""
    base_url = DEFAULT_BASE_URL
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


def main():
    st.title("🔬 APPID: 51 実際のデータ格納構造ビューア")

    secret_key, secret_base, key_src = _get_pocket_config()

    with st.sidebar:
        st.header("接続設定")
        # 401切り分け用に一時入力も可能（空欄なら Secrets を使用）
        manual_key = st.text_input(
            "APIキー一時上書き（任意）",
            value="",
            type="password",
            placeholder="空欄なら Secrets を使用",
        ).strip()
        base_url = st.text_input("Base URL", value=secret_base).strip().rstrip("/")
        query_str = st.text_input("query パラメータ", value="limit 5 offset 0")
        if st.button("📡 APIを取得して構造を見る", type="primary", use_container_width=True):
            st.session_state["run_inspect"] = True

    active_key = manual_key or secret_key
    active_src = "画面一時入力" if manual_key else key_src

    st.caption(
        f"Endpoint: `{base_url}/api/apps/{APP_ID}/records` ／ キー元: `{active_src}` ／ キー有無: `{'あり' if active_key else 'なし'}`"
    )

    if not active_key:
        st.warning("APIキーが未設定です。Secrets に設定するか、サイドバーの「APIキー一時上書き」に入力してください。")
        return

    resp = requests.get(
        f"{base_url}/api/apps/{APP_ID}/records",
        headers={"X-At-Pocket-API-Key": active_key, "Accept": "application/json"},
        params={"query": query_str},
        timeout=25,
    )

    st.markdown(f"### 1. HTTP 応答：`{resp.status_code}`")
    try:
        payload = resp.json()
    except Exception:
        st.code(resp.text)
        return

    if resp.status_code != 200:
        st.error("APIエラーが返っています。キーの有効性や APPID 51 の権限をご確認ください。")
        st.json(payload)
        return

    st.markdown("### 2. レスポンス外側の構造（トップレベルキー・型）")
    if isinstance(payload, dict):
        st.write({k: type(v).__name__ for k, v in payload.items()})
        raw_list = None
        for k in ("records", "Data", "Records", "items", "Items"):
            if isinstance(payload.get(k), list):
                raw_list = payload[k]
                st.success(f"レコード配列キー：`{k}`（取得件数：{len(raw_list)} 件）")
                break
        if raw_list is None:
            raw_list = []
    elif isinstance(payload, list):
        raw_list = payload
        st.success(f"トップレベルが配列（取得件数：{len(raw_list)} 件）")
    else:
        raw_list = []
        st.json(payload)

    if not raw_list:
        st.warning("レコード配列が空（0件）です。")
        return

    idx = st.selectbox(
        "構造を確認するレコード番号（0が最新側）",
        options=list(range(len(raw_list))),
        format_func=lambda i: f"#{i}",
    )
    one_raw = raw_list[idx]

    st.markdown(f"### 3. レコード `#{idx}` の生JSON（そのままの形）")
    st.json(one_raw)

    st.markdown(f"### 4. レコード `#{idx}` の全キー・値・型（`record` 内を展開して表示）")
    rec_body = one_raw.get("record") if isinstance(one_raw, dict) and isinstance(one_raw.get("record"), dict) else {}
    flat_items = []
    if isinstance(one_raw, dict):
        for k, v in one_raw.items():
            if k == "record":
                continue
            flat_items.append((f"[外枠] {k}", v))
        for k, v in rec_body.items():
            flat_items.append((f"[record] {k}", v))

    table_rows = []
    for key_label, val in flat_items:
        val_preview = (
            json.dumps(val, ensure_ascii=False)
            if isinstance(val, (dict, list))
            else str(val) if val is not None else ""
        )
        table_rows.append(
            {
                "格納位置・キー": key_label,
                "値（JSON/文字列）": val_preview,
                "Python型": type(val).__name__,
            }
        )

    st.dataframe(table_rows, use_container_width=True, hide_index=True)


if __name__ == "__main__":
    main()