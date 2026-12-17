import json
import requests
import streamlit as st

st.set_page_config(page_title="APPID: 51 切り分け", layout="wide")

APP_ID = 51
DEFAULT_BASE_URL = "https://app070.at-pocket.com/arkf05_bb"


def get_cfg() -> tuple[str, str]:
    api_key = ""
    base_url = DEFAULT_BASE_URL
    try:
        sec = st.secrets.get("ATPOCKET_API_TOKEN")
        if isinstance(sec, dict):
            api_key = str(sec.get("api_key") or sec.get("token") or "").strip()
            if sec.get("base_url"):
                base_url = str(sec.get("base_url")).strip()
        elif sec:
            api_key = str(sec).strip()
    except Exception:
        pass
    return api_key, base_url.rstrip("/")


def main():
    st.title("🔧 APPID: 51 表示されない原因の切り分け")
    s_key, s_base = get_cfg()

    with st.sidebar:
        override_key = st.text_input("APIキー一時上書き（任意）", type="password").strip()
        base_url = st.text_input("Base URL", value=s_base).strip().rstrip("/")
        query_str = st.text_input("query", value="order by recordId desc limit 50 offset 0")
        target_no = st.text_input("探す見積番号", value="260920").strip()
        run_btn = st.button("今すぐ取得（キャッシュなし）", type="primary", use_container_width=True)

    api_key = override_key or s_key
    st.caption(f"URL: `{base_url}/api/apps/{APP_ID}/records` ／ キー有無: `{'あり' if api_key else 'なし'}`")

    if not run_btn and "last_resp" not in st.session_state:
        st.info("サイドバーの「今すぐ取得（キャッシュなし）」を押してください。")
        return

    if run_btn:
        if not api_key:
            st.error("APIキーが未設定です。Secrets に設定するか、サイドバーに入力してください。")
            return
        resp = requests.get(
            f"{base_url}/api/apps/{APP_ID}/records",
            headers={"X-At-Pocket-API-Key": api_key, "Accept": "application/json"},
            params={"query": query_str},
            timeout=25,
        )
        st.session_state["last_resp"] = {
            "status": resp.status_code,
            "text": resp.text,
        }

    info = st.session_state["last_resp"]
    st.markdown(f"### HTTP ステータス：`{info['status']}`")

    try:
        data = json.loads(info["text"])
    except Exception:
        st.code(info["text"])
        return

    if info["status"] != 200:
        st.error("APIが正常終了（200）を返していません。")
        st.json(data)
        return

    recs = data.get("records") if isinstance(data, dict) else (data if isinstance(data, list) else [])
    st.success(f"取得件数：{len(recs)} 件")

    if not recs:
        st.json(data)
        return

    hits = []
    for i, item in enumerate(recs):
        rec = item.get("record", item) if isinstance(item, dict) else {}
        if isinstance(rec, dict):
            for k, v in rec.items():
                if target_no and target_no in str(v):
                    hits.append((i + 1, item.get("recordId"), k, str(v)))

    if hits:
        st.success(f"「{target_no}」一致：{hits}")
    else:
        st.warning(f"今回の取得分（{len(recs)}件）に「{target_no}」は含まれていません。")

    st.json(recs[0])


if __name__ == "__main__":
    main()