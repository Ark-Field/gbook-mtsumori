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