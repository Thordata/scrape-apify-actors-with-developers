import asyncio
import os
import re
from typing import Any, Dict, List, Optional, Tuple

import httpx
import pandas as pd
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from tenacity import retry, stop_after_attempt, wait_exponential_jitter
from tqdm import tqdm
from datetime import datetime
from urllib.parse import urlencode


APIFY_BASE_URL = "https://apify.com"

# Algolia Store 索引（用于获取 2 万多个公开 Actors）
ALGOLIA_APP_ID = os.getenv("APIFY_STORE_ALGOLIA_APP_ID")
ALGOLIA_API_KEY = os.getenv("APIFY_STORE_ALGOLIA_API_KEY")

# 抓取参数（可通过环境变量覆盖）
HITS_PER_PAGE = int(os.getenv("APIFY_STORE_HITS_PER_PAGE", "100"))
ALGOLIA_PAGE_CONCURRENCY = int(os.getenv("APIFY_STORE_PAGE_CONCURRENCY", "15"))
PROFILE_CONCURRENCY = int(os.getenv("APIFY_STORE_PROFILE_CONCURRENCY", "30"))
LIMIT_ACTORS = int(os.getenv("APIFY_STORE_LIMIT_ACTORS", "0"))  # 0 表示不限制
OUTPUT_BASENAME = os.getenv("APIFY_STORE_OUTPUT_BASENAME", "apify_actors_with_developers")
ALGOLIA_PAGINATION_LIMIT = int(os.getenv("APIFY_STORE_PAGINATION_LIMIT", "16000"))


def _algolia_index_url() -> str:
    if not ALGOLIA_APP_ID:
        raise RuntimeError("Missing env var: APIFY_STORE_ALGOLIA_APP_ID")
    return f"https://{ALGOLIA_APP_ID.lower()}-dsn.algolia.net/1/indexes/prod_PUBLIC_STORE/query"


async def fetch_json(client: httpx.AsyncClient, url: str, params: Dict[str, Any] | None = None) -> Dict[str, Any]:
    resp = await client.get(url, params=params, timeout=30)
    resp.raise_for_status()
    return resp.json()


async def fetch_text(client: httpx.AsyncClient, url: str) -> str:
    resp = await client.get(url, timeout=30, follow_redirects=True)
    resp.raise_for_status()
    return resp.text


@retry(stop=stop_after_attempt(5), wait=wait_exponential_jitter(initial=1, max=20))
async def fetch_text_retry(client: httpx.AsyncClient, url: str) -> str:
    return await fetch_text(client, url)


def _algolia_headers() -> Dict[str, str]:
    if not ALGOLIA_APP_ID or not ALGOLIA_API_KEY:
        raise RuntimeError("Missing env vars: APIFY_STORE_ALGOLIA_APP_ID and/or APIFY_STORE_ALGOLIA_API_KEY")
    return {
        "x-algolia-application-id": ALGOLIA_APP_ID,
        "x-algolia-api-key": ALGOLIA_API_KEY,
        "content-type": "application/json",
    }


@retry(stop=stop_after_attempt(5), wait=wait_exponential_jitter(initial=1, max=20))
async def algolia_query(client: httpx.AsyncClient, params: Dict[str, Any]) -> Dict[str, Any]:
    resp = await client.post(
        _algolia_index_url(),
        headers=_algolia_headers(),
        json={"params": urlencode(params)},
        timeout=60,
    )
    resp.raise_for_status()
    return resp.json()


async def list_all_acts(client: httpx.AsyncClient) -> List[Dict[str, Any]]:
    """通过 Algolia prod_PUBLIC_STORE 索引获取所有 Store 中的 Actors 元数据。"""
    # Algolia 常有 paginationLimitedTo（例如 16000），无法直接 page 全量拿完。
    # 这里使用 modifiedAt 数值分段，确保每段命中数 <= ALGOLIA_PAGINATION_LIMIT，再分页抓取每段。

    def numeric_filter_for_range(lo: int, hi: int) -> str:
        # AND 使用逗号分隔
        return f"modifiedAt>={lo},modifiedAt<{hi}"

    async def count_range(lo: int, hi: int) -> int:
        d = await algolia_query(
            client,
            {
                "query": "",
                "hitsPerPage": 0,
                "page": 0,
                "numericFilters": numeric_filter_for_range(lo, hi),
            },
        )
        return int(d.get("nbHits", 0))

    async def fetch_range(lo: int, hi: int) -> List[Dict[str, Any]]:
        first = await algolia_query(
            client,
            {
                "query": "",
                "hitsPerPage": HITS_PER_PAGE,
                "page": 0,
                "numericFilters": numeric_filter_for_range(lo, hi),
            },
        )
        nb_pages = int(first.get("nbPages", 0))

        sem = asyncio.Semaphore(ALGOLIA_PAGE_CONCURRENCY)

        async def fetch_page(p: int) -> List[Dict[str, Any]]:
            async with sem:
                d = await algolia_query(
                    client,
                    {
                        "query": "",
                        "hitsPerPage": HITS_PER_PAGE,
                        "page": p,
                        "numericFilters": numeric_filter_for_range(lo, hi),
                    },
                )
                hits = d.get("hits", []) or []
                return [h for h in hits if h.get("username") and h.get("name")]

        # 注意 first page 已取过，但为了简单/一致性这里仍从 0 开始并发抓（成本可接受）
        pages = list(range(nb_pages))
        batch_size = ALGOLIA_PAGE_CONCURRENCY * 4
        items: List[Dict[str, Any]] = []
        for i in range(0, len(pages), batch_size):
            chunk = pages[i : i + batch_size]
            results = await asyncio.gather(*(fetch_page(p) for p in chunk))
            for part in results:
                items.extend(part)
            if LIMIT_ACTORS and len(items) >= LIMIT_ACTORS:
                return items[:LIMIT_ACTORS]
        return items

    # 分段：覆盖一个足够大的 epoch 上界
    hi_global = 10_000_000_000  # ~2286 年
    pending: List[Tuple[int, int]] = [(0, hi_global)]
    ranges: List[Tuple[int, int, int]] = []  # (lo, hi, count)

    # BFS 拆分直到每段 <= pagination limit
    for _ in range(200):  # 防止意外无限拆分
        if not pending:
            break
        lo, hi = pending.pop()
        cnt = await count_range(lo, hi)
        if cnt == 0:
            continue
        if cnt > ALGOLIA_PAGINATION_LIMIT and hi - lo > 1:
            mid = (lo + hi) // 2
            pending.append((lo, mid))
            pending.append((mid, hi))
        else:
            ranges.append((lo, hi, cnt))

    # 抓取每段并合并（按 objectID 去重）
    acts_by_id: Dict[str, Dict[str, Any]] = {}
    for lo, hi, cnt in tqdm(sorted(ranges, key=lambda x: x[0]), desc="Fetch Algolia ranges"):
        hits = await fetch_range(lo, hi)
        for h in hits:
            oid = str(h.get("objectID") or f"{h.get('username')}/{h.get('name')}")
            acts_by_id[oid] = h
        if LIMIT_ACTORS and len(acts_by_id) >= LIMIT_ACTORS:
            break

    acts = list(acts_by_id.values())
    if LIMIT_ACTORS:
        acts = acts[:LIMIT_ACTORS]
    return acts


def parse_actor_page(html: str) -> Dict[str, Any]:
    """从 Actor 页面 HTML 中解析价格、收藏数、用户数等信息。"""
    soup = BeautifulSoup(html, "html.parser")

    # 去掉 style / script / noscript，避免 CSS 文本干扰解析
    for tag in soup(["style", "script", "noscript"]):
        tag.decompose()

    # Actor 名称
    name = ""
    h1 = soup.find("h1")
    if h1:
        name = h1.get_text(strip=True)

    # 简单启发式解析：查找包含关键字的文本
    def find_text_contains(keyword: str) -> str:
        el = soup.find(string=lambda s: isinstance(s, str) and keyword in s)
        if not el:
            return ""
        # 返回该文本所在块的精简内容
        return el.parent.get_text(strip=True)

    pricing = ""
    # 定价通常有 $ / month / run / credit 等字样
    for kw in ["Pricing", "From $", "/month", "/ run", "Credits"]:
        pricing = find_text_contains(kw)
        if pricing:
            break

    bookmarked = ""
    for kw in ["Bookmarked", "bookmarks", "Bookmarks"]:
        bookmarked = find_text_contains(kw)
        if bookmarked:
            break

    total_users = ""
    monthly_users = ""
    for kw in ["Total users", "total users"]:
        total_users = find_text_contains(kw)
        if total_users:
            break
    for kw in ["Monthly active users", "Monthly users", "MAU"]:
        monthly_users = find_text_contains(kw)
        if monthly_users:
            break

    # 开发者信息：通常在页面顶部作者卡片里
    developer_name = ""
    developer_url = ""
    author_link = None
    for a in soup.find_all("a"):
        href = a.get("href") or ""
        if href.startswith("/") and href.count("/") == 1 and "apify.com" not in href:
            # 形如 /epctex
            author_link = a
            break
    if author_link:
        developer_name = author_link.get_text(strip=True)
        developer_url = APIFY_BASE_URL + (author_link.get("href") or "")

    return {
        "actor_name_from_page": name,
        "pricing_raw": pricing,
        "bookmarked_raw": bookmarked,
        "total_users_raw": total_users,
        "monthly_users_raw": monthly_users,
        "developer_name_from_actor_page": developer_name,
        "developer_url": developer_url,
    }


def parse_developer_profile(html: str) -> Dict[str, Any]:
    """从开发者主页解析加入时间和联系方式链接。"""
    soup = BeautifulSoup(html, "html.parser")

    # 同样去掉样式和脚本
    for tag in soup(["style", "script", "noscript"]):
        tag.decompose()

    def extract_from_root(root: BeautifulSoup) -> Tuple[str, List[str]]:
        # "Joined" is often split across multiple spans, so regex over the full text blob is more reliable.
        joined_local = ""
        text_blob = " ".join(root.stripped_strings)
        m = re.search(r"\bJoined\s+[A-Za-z]+\s+\d{4}\b", text_blob)
        if m:
            joined_local = m.group(0)
        else:
            # 兜底：如果页面直接有 "Joined July 2019" 这样的完整节点
            for el in root.find_all(string=True):
                text = el.strip()
                if text.startswith("Joined "):
                    joined_local = text
                    break

        contacts_local: List[str] = []
        for a in root.find_all("a"):
            href = a.get("href") or ""
            if not href:
                continue
            if href.startswith("mailto:") or href.startswith("tel:"):
                contacts_local.append(href)
            elif href.startswith("http://") or href.startswith("https://"):
                # 排除 Apify 内部链接，只收集外部
                if "apify.com" not in href:
                    contacts_local.append(href)

        for text in root.stripped_strings:
            if "@" in text and "." in text and " " not in text:
                contacts_local.append(text)

        return joined_local, contacts_local

    # Prefer extracting from <main> to avoid global footer/header link noise.
    main_root = soup.find("main")
    root = main_root or soup.body or soup

    joined, contacts = extract_from_root(root)

    # Fallback: if <main> has no contacts, remove header/footer and extract from the remaining body.
    if not contacts:
        fallback = BeautifulSoup(str(soup), "html.parser")
        for tag in fallback(["style", "script", "noscript"]):
            tag.decompose()
        for tag in fallback.find_all(["header", "footer"]):
            tag.decompose()
        joined2, contacts2 = extract_from_root(fallback.body or fallback)
        joined = joined or joined2
        contacts = contacts2

    contacts_str = ", ".join(sorted(set(contacts)))

    # 显示名称
    display_name = ""
    h1 = soup.find("h1")
    if h1:
        display_name = h1.get_text(strip=True)

    return {
        "developer_display_name": display_name,
        "developer_joined": joined,
        "developer_contacts": contacts_str,
    }


def pricing_summary_from_algolia(hit: Dict[str, Any]) -> str:
    """把 currentPricingInfo 转成可读摘要（尽量真实有效，缺失则返回空）。"""
    info = hit.get("currentPricingInfo") or {}
    model = info.get("pricingModel")
    if not model:
        return ""

    parts = [str(model)]

    # 常见字段
    minimal = info.get("minimalMaxTotalChargeUsd")
    if minimal is not None:
        parts.append(f"minimalMaxTotalChargeUsd={minimal}")

    # FLAT_PRICE_PER_MONTH：通常有 pricePerUnitUsd（单位：月）
    if model == "FLAT_PRICE_PER_MONTH":
        price = info.get("pricePerUnitUsd")
        if price is not None:
            parts.append(f"{price} USD/month")
        trial = info.get("trialMinutes")
        if trial is not None:
            parts.append(f"trialMinutes={trial}")

    # PRICE_PER_DATASET_ITEM：通常有 unitName + tieredPricing
    if model == "PRICE_PER_DATASET_ITEM":
        unit = info.get("unitName")
        if unit:
            parts.append(f"unit={unit}")
        tiered = info.get("tieredPricing") or {}
        if isinstance(tiered, dict) and "FREE" in tiered:
            free = tiered["FREE"].get("tieredUnitPriceUsd")
            if free is not None:
                parts.append(f"FREE={free} USD/item")

    # 常见：PAY_PER_EVENT
    ppe = info.get("pricingPerEvent") or {}
    events = (ppe.get("actorChargeEvents") or {}) if isinstance(ppe, dict) else {}
    if isinstance(events, dict) and events:
        # 找 primary event（若没有就取第一个）
        primary_key = None
        for k, v in events.items():
            if isinstance(v, dict) and v.get("isPrimaryEvent"):
                primary_key = k
                break
        if not primary_key:
            primary_key = next(iter(events.keys()))
        ev = events.get(primary_key) or {}
        title = ev.get("eventTitle") or primary_key
        tiered = (ev.get("eventTieredPricingUsd") or {}) if isinstance(ev, dict) else {}
        free_price = None
        if isinstance(tiered, dict) and "FREE" in tiered:
            free_price = tiered["FREE"].get("tieredEventPriceUsd")
        if free_price is not None:
            parts.append(f"primaryEvent={title}")
            parts.append(f"FREE={free_price} USD/event")

    return "; ".join(parts)


def safe_int(v: Any) -> Optional[int]:
    try:
        if v is None or v == "":
            return None
        return int(v)
    except Exception:
        return None


def write_excel(rows: List[Dict[str, Any]], path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "actors"

    headers = list(rows[0].keys()) if rows else []
    ws.append(headers)

    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(bold=True, color="FFFFFF")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment

    # 写数据
    for r in rows:
        ws.append([r.get(h, "") for h in headers])

    # 冻结首行
    ws.freeze_panes = "A2"

    # 超链接（actor_url / developer_profile_url）
    def set_link(row_idx: int, col_name: str) -> None:
        if col_name not in headers:
            return
        col_idx = headers.index(col_name) + 1
        cell = ws.cell(row=row_idx, column=col_idx)
        val = cell.value
        if isinstance(val, str) and val.startswith("http"):
            cell.hyperlink = val
            cell.style = "Hyperlink"

    for i in range(2, len(rows) + 2):
        set_link(i, "actor_url")
        set_link(i, "developer_profile_url")

    # 自动列宽（上限避免“联系方式”过宽）
    for col_idx, h in enumerate(headers, start=1):
        max_len = len(h)
        for row_idx in range(2, len(rows) + 2):
            v = ws.cell(row=row_idx, column=col_idx).value
            if v is None:
                continue
            s = str(v)
            max_len = max(max_len, len(s))
        width = min(max(12, max_len + 2), 60)
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    # 让长文本可换行
    wrap_cols = {"pricing", "developer_contacts"}
    for col in wrap_cols:
        if col in headers:
            col_idx = headers.index(col) + 1
            for row_idx in range(2, len(rows) + 2):
                ws.cell(row=row_idx, column=col_idx).alignment = Alignment(wrap_text=True, vertical="top")

    wb.save(path)


async def main() -> None:
    # 禁用 HTTP/2，避免在某些 Windows + Git Bash 环境下的兼容性问题
    async with httpx.AsyncClient(http2=False, headers={"User-Agent": "Mozilla/5.0 (compatible; ApifyActorsScraper/1.0)"}) as client:
        acts = await list_all_acts(client)

        # 先拉开发者主页（按 username 去重），补齐 Joined/联系方式
        usernames = sorted({a.get("username") for a in acts if a.get("username")})
        sem_profile = asyncio.Semaphore(PROFILE_CONCURRENCY)
        dev_cache: Dict[str, Dict[str, Any]] = {}

        # 失败日志（便于区分“确实没填” vs “抓取失败/网络问题”）
        failures: List[Dict[str, Any]] = []

        async def fetch_dev(username: str) -> Tuple[str, Dict[str, Any]]:
            async with sem_profile:
                url = f"{APIFY_BASE_URL}/{username}"
                try:
                    html = await fetch_text_retry(client, url)
                    info = parse_developer_profile(html)
                    info["developer_profile_url"] = url
                    return username, info
                except Exception as e:
                    failures.append({"username": username, "url": url, "error": repr(e)})
                    return username, {"developer_profile_url": url, "developer_display_name": "", "developer_joined": "", "developer_contacts": ""}

        batch_size = PROFILE_CONCURRENCY * 6
        for i in tqdm(range(0, len(usernames), batch_size), desc="Fetch developer profiles"):
            chunk = usernames[i : i + batch_size]
            results = await asyncio.gather(*(fetch_dev(u) for u in chunk))
            for u, info in results:
                dev_cache[u] = info

        rows: List[Dict[str, Any]] = []
        for hit in tqdm(acts, desc="Build rows"):
            username = hit.get("username") or ""
            name = hit.get("name") or ""
            title = hit.get("title") or ""

            actor_url = f"{APIFY_BASE_URL}/{username}/{name}" if username and name else ""
            stats = hit.get("stats") or {}
            bookmark_count = safe_int(stats.get("bookmarkCount") or hit.get("bookmarkCount"))
            total_users = safe_int(stats.get("totalUsers") or hit.get("totalUsers"))
            monthly_users = safe_int(stats.get("totalUsers30Days"))

            dev = dev_cache.get(username, {})
            developer_name = (hit.get("userFullName") or dev.get("developer_display_name") or username).strip()
            developer_profile_url = dev.get("developer_profile_url") or (f"{APIFY_BASE_URL}/{username}" if username else "")

            rows.append(
                {
                    "actor_url": actor_url,
                    "actor_name": title,
                    "pricing": pricing_summary_from_algolia(hit),
                    "bookmarked": bookmark_count if bookmark_count is not None else "",
                    "total_users": total_users if total_users is not None else "",
                    "monthly_active_users": monthly_users if monthly_users is not None else "",
                    "developer_name": developer_name,
                    "developer_profile_url": developer_profile_url,
                    "developer_joined": dev.get("developer_joined", ""),
                    "developer_contacts": dev.get("developer_contacts", ""),
                }
            )

        df = pd.DataFrame(rows)
        csv_path = f"{OUTPUT_BASENAME}.csv"
        md_path = f"{OUTPUT_BASENAME}.md"
        xlsx_path = f"{OUTPUT_BASENAME}.xlsx"
        df.to_csv(csv_path, index=False, encoding="utf-8-sig")

        with open(md_path, "w", encoding="utf-8") as f:
            f.write(df.head(200).to_markdown(index=False))

        # 写 Excel（若文件被占用则自动换带时间戳文件名）
        try:
            write_excel(rows, xlsx_path)
        except PermissionError:
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            fallback = f"{OUTPUT_BASENAME}_{ts}.xlsx"
            write_excel(rows, fallback)
            xlsx_path = fallback

        if failures:
            pd.DataFrame(failures).to_csv("developer_profile_failures.csv", index=False, encoding="utf-8-sig")

        print(f"Total actors (Algolia hits): {len(acts)}")
        print(f"Rows written: {len(rows)}")
        print(f"Wrote: {csv_path}, {md_path}, {xlsx_path}")


if __name__ == "__main__":
    asyncio.run(main())

