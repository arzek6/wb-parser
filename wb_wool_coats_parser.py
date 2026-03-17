import asyncio
import json
import random
from dataclasses import dataclass
from datetime import datetime
from typing import Any, Dict, Iterable, List, Optional, Tuple

import aiohttp
from openpyxl import Workbook

SEARCH_URL = "https://api-android.wildberries.ru/__internal/search/exactmatch/ru/common/v14/search"
DETAIL_URL = "https://api-android.wildberries.ru/__internal/card/cards/v4/detail"

DEFAULT_QUERY = "пальто из натуральной шерсти"
DEFAULT_DEST = "-1257786"
DEFAULT_SPP = "40"
DEFAULT_PAGE_START = 1


def random_user_agent() -> str:
    browsers = ["Chrome", "Firefox", "Safari", "Edge"]
    platforms = [
        "Windows NT 10.0; Win64; x64",
        "Macintosh; Intel Mac OS X 10_15_7",
        "X11; Linux x86_64",
    ]
    browser = random.choice(browsers)
    platform = random.choice(platforms)
    major = random.randint(110, 140)
    minor = random.randint(0, 9999)
    patch = random.randint(0, 200)
    if browser == "Firefox":
        return f"Mozilla/5.0 ({platform}; rv:{major}.0) Gecko/20100101 Firefox/{major}.0"
    if browser == "Safari":
        return (
            f"Mozilla/5.0 ({platform}) AppleWebKit/605.1.15 (KHTML, like Gecko) "
            f"Version/{random.randint(14, 17)}.0 Safari/605.1.15"
        )
    return (
        f"Mozilla/5.0 ({platform}) AppleWebKit/537.36 (KHTML, like Gecko) "
        f"{browser}/{major}.0.{minor}.{patch} Safari/537.36"
    )


BASKETS_BY_VOL = {
    "01": (0, 143),
    "02": (144, 287),
    "03": (288, 431),
    "04": (432, 719),
    "05": (720, 1007),
    "06": (1008, 1061),
    "07": (1062, 1115),
    "08": (1116, 1169),
    "09": (1170, 1313),
    "10": (1314, 1601),
    "11": (1602, 1655),
    "12": (1656, 1919),
    "13": (1920, 2045),
    "14": (2046, 2199),
    "15": (2200, 2400),
    "16": (2400, 5000),
}

def vol_to_basket(vol: int) -> Optional[str]:
    for basket, (lo, hi) in BASKETS_BY_VOL.items():
        if lo <= vol <= hi:
            return basket
    return None


def build_card_json_url(nm_id: int) -> Optional[str]:
    vol = nm_id // 100000
    part = nm_id // 1000
    basket = vol_to_basket(vol)
    if not basket:
        return None
    return f"https://basket-{basket}.wbbasket.ru/vol{vol}/part{part}/{nm_id}/info/ru/card.json"


def build_image_urls(nm_id: int, photo_count: int) -> List[str]:
    if not photo_count or photo_count < 1:
        return []
    vol = nm_id // 100000
    part = nm_id // 1000
    basket = vol_to_basket(vol)
    if not basket:
        return []
    base = f"https://basket-{basket}.wbbasket.ru/vol{vol}/part{part}/{nm_id}/images/big"
    return [f"{base}/{i}.webp" for i in range(1, photo_count + 1)]


def first(items: List[dict]) -> Optional[dict]:
    return items[0] if items else None


def safe_json(obj: Any) -> str:
    try:
        return json.dumps(obj, ensure_ascii=False, separators=(",", ":"))
    except Exception:
        return ""


def extract_country_of_origin(card_json: Dict[str, Any]) -> str:
    for opt in card_json.get("options") or []:
        if str(opt.get("name", "")).strip().lower() == "страна производства":
            return str(opt.get("value") or "").strip()
    return ""


def extract_sizes_from_card_json(card_json: Dict[str, Any]) -> List[str]:
    sizes: List[str] = []
    sizes_table = card_json.get("sizes_table") or {}
    values = sizes_table.get("values") or []
    for row in values:
        tech = str(row.get("tech_size") or "").strip()
        if tech:
            sizes.append(tech)
    out: List[str] = []
    seen = set()
    for s in sizes:
        if s not in seen:
            out.append(s)
            seen.add(s)
    return out


def extract_sizes_and_stock_from_detail(detail_json: Dict[str, Any]) -> Tuple[List[str], int]:
    products = detail_json.get("products") or []
    product = first(products) or {}
    sizes = product.get("sizes") or []

    size_names: List[str] = []
    stock_total = 0
    for s in sizes:
        name = (s.get("name") or s.get("origName") or "").strip()
        if name:
            size_names.append(name)
        for st in (s.get("stocks") or []):
            qty = st.get("qty")
            if isinstance(qty, int):
                stock_total += qty

    out_sizes: List[str] = []
    seen = set()
    for n in size_names:
        if n not in seen:
            out_sizes.append(n)
            seen.add(n)
    return out_sizes, stock_total


def extract_price_from_detail(detail_json: Dict[str, Any]) -> Optional[float]:
    products = detail_json.get("products") or []
    product = first(products) or {}
    sizes = product.get("sizes") or []
    first_size = first(sizes) or {}
    price = first_size.get("price") or {}
    value = price.get("product")
    if value is None:
        value = price.get("basic")
    if isinstance(value, int):
        return value / 100.0
    return None


@dataclass
class ProductRow:
    product_url: str
    nm_id: int
    name: str
    price: Optional[float]
    description: str
    image_urls: List[str]
    characteristics_structured: Dict[str, Any]
    seller_name: str
    seller_url: str
    sizes: List[str]
    stock_total: int
    rating: Optional[float]
    reviews_count: Optional[int]
    country_of_origin: str


class WBClient:
    def __init__(self, *, dest: str, spp: str, concurrency: int = 15, timeout_s: int = 25):
        self.dest = dest
        self.spp = spp
        self.timeout_s = timeout_s
        self._sem = asyncio.Semaphore(concurrency)

    def base_headers(self) -> Dict[str, str]:
        return {
            "User-Agent": random_user_agent(),
            "Content-Type": "application/json; charset=UTF-8",
            "Accept": "*/*",
            "Origin": "https://www.wildberries.ru",
            "Referer": "https://www.wildberries.ru/",
        }

    async def get_data(
        self, session: aiohttp.ClientSession, url: str, params: Optional[Dict[str, Any]] = None
    ) -> Optional[Dict[str, Any]]:
        async with self._sem:
            for attempt in range(1, 5):
                try:
                    async with session.get(
                        url,
                        params=params,
                        headers=self.base_headers(),
                        ssl=False,
                        timeout=aiohttp.ClientTimeout(total=self.timeout_s),
                    ) as resp:
                        if resp.status == 404:
                            return None
                        if resp.status in (429, 500, 502, 503, 504):
                            await asyncio.sleep(attempt * 1.5)
                            continue
                        resp.raise_for_status()
                        return await resp.json(content_type=None)
                except (aiohttp.ClientError, asyncio.TimeoutError):
                    await asyncio.sleep(attempt * 1.5)
        return None

    async def search_page(
        self, session: aiohttp.ClientSession, *, query: str, page: int
    ) -> Optional[Dict[str, Any]]:
        params = {
            "ab_testing": "false",
            "appType": "32",
            "curr": "rub",
            "dest": self.dest,
            "hide_dtype": "11",
            "hide_vflags": "4294967296",
            "lang": "ru",
            "locale": "ru",
            "page": page,
            "query": query,
            "resultset": "catalog",
            "sort": "popular",
            "spp": self.spp,
            "suppressSpellcheck": "false",
            "scale": "2",
        }
        return await self.get_data(session, SEARCH_URL, params=params)

    async def detail(self, session: aiohttp.ClientSession, *, nm_id: int) -> Optional[Dict[str, Any]]:
        params = {
            "ab_testing": "false",
            "appType": "32",
            "curr": "rub",
            "dest": self.dest,
            "hide_dtype": "11",
            "hide_vflags": "4294967296",
            "lang": "ru",
            "locale": "ru",
            "nm": nm_id,
            "spp": self.spp,
        }
        return await self.get_data(session, DETAIL_URL, params=params)

    async def card_json(self, session: aiohttp.ClientSession, *, nm_id: int) -> Optional[Dict[str, Any]]:
        url = build_card_json_url(nm_id)
        if not url:
            return None
        return await self.get_data(session, url, params=None)


async def fetch_product_row(client: WBClient, session: aiohttp.ClientSession, nm_id: int) -> Optional[ProductRow]:
    detail_task = asyncio.create_task(client.detail(session, nm_id=nm_id))
    card_task = asyncio.create_task(client.card_json(session, nm_id=nm_id))
    detail_json, card_json = await asyncio.gather(detail_task, card_task)

    if not detail_json or not (detail_json.get("products") or []):
        return None

    product = (detail_json.get("products") or [])[0] or {}
    seller_name = str(product.get("supplier") or "").strip()
    supplier_id = product.get("supplierId")
    if not supplier_id:
        supplier_id = None
    if supplier_id:
        seller_url = f"https://www.wildberries.ru/seller/{supplier_id}"
    else:
        seller_url = ""
    name = str(product.get("name") or "").strip()
    rating = product.get("nmReviewRating")
    if not rating:
        rating = product.get("reviewRating")
    if not rating:
        rating = product.get("rating")
    if not rating:
        rating = None
    reviews = product.get("nmFeedbacks")
    if not reviews:
        reviews = product.get("feedbacks")
    if not reviews:
        reviews = None

    price = extract_price_from_detail(detail_json)
    sizes_from_detail, stock_total = extract_sizes_and_stock_from_detail(detail_json)
    description = ""
    characteristics_structured: Dict[str, Any] = {}
    image_urls: List[str] = []
    country = ""
    sizes_from_card: List[str] = []

    if card_json:
        description = str(card_json.get("description") or "").strip()

        characteristics_structured = {
            "grouped_options": card_json.get("grouped_options"),
            "options": card_json.get("options"),
        }
        photo_count = ((card_json.get("media") or {}).get("photo_count")) or 0
        if isinstance(photo_count, int):
            image_urls = build_image_urls(nm_id, photo_count)
        country = extract_country_of_origin(card_json)
        sizes_from_card = extract_sizes_from_card_json(card_json)

    sizes = sizes_from_detail or sizes_from_card

    return ProductRow(
        product_url=f"https://www.wildberries.ru/catalog/{nm_id}/detail.aspx",
        nm_id=nm_id,
        name=name,
        price=price,
        description=description,
        image_urls=image_urls,
        characteristics_structured=characteristics_structured,
        seller_name=seller_name,
        seller_url=seller_url,
        sizes=sizes,
        stock_total=stock_total,
        rating=rating,
        reviews_count=reviews,
        country_of_origin=country,
    )


async def collect_catalog(
    *,
    query: str,
    dest: str,
    spp: str,
    max_pages: Optional[int],
    max_products: Optional[int],
    concurrency: int,
) -> List[ProductRow]:
    client = WBClient(dest=dest, spp=spp, concurrency=concurrency)
    connector = aiohttp.TCPConnector(limit=concurrency, ssl=False)
    async with aiohttp.ClientSession(connector=connector) as session:
        page = DEFAULT_PAGE_START
        total: Optional[int] = None
        seen: set[int] = set()
        nm_ids: List[int] = []

        while True:
            if max_pages and page > max_pages:
                break

            data = await client.search_page(session, query=query, page=page)
            if not data:
                break

            products = data.get("products") or []
            if not products:
                break

            if total is None:
                t = data.get("total")
                if isinstance(t, int):
                    total = t

            for p in products:
                try:
                    nm_id = int(p["id"])
                except Exception:
                    continue
                if nm_id in seen:
                    continue
                seen.add(nm_id)
                nm_ids.append(nm_id)
                if max_products and len(nm_ids) >= max_products:
                    break

            if max_products and len(nm_ids) >= max_products:
                break

            if total is not None and len(nm_ids) >= total:
                break

            page += 1

        rows: List[ProductRow] = []
        tasks = [asyncio.create_task(fetch_product_row(client, session, nm_id)) for nm_id in nm_ids]

        for coro in asyncio.as_completed(tasks):
            row = await coro
            if row:
                rows.append(row)

        rows.sort(key=lambda r: r.nm_id)
        return rows


def write_xlsx(path: str, rows: Iterable[ProductRow]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "catalog"

    headers = [
        "Ссылка на товар",
        "Артикул",
        "Название",
        "Цена",
        "Описание",
        "Ссылки на изображения",
        "Характеристики (структура JSON)",
        "Название селлера",
        "Ссылка на селлера",
        "Размеры",
        "Остатки (число)",
        "Рейтинг",
        "Количество отзывов",
        "Страна производства",
    ]
    ws.append(headers)

    for r in rows:
        ws.append(
            [
                r.product_url,
                r.nm_id,
                r.name,
                r.price,
                r.description,
                ", ".join(r.image_urls),
                safe_json(r.characteristics_structured),
                r.seller_name,
                r.seller_url,
                ", ".join(r.sizes),
                r.stock_total,
                r.rating,
                r.reviews_count,
                r.country_of_origin,
            ]
        )

    wb.save(path)


def filter_rows(rows: Iterable[ProductRow]) -> List[ProductRow]:
    out: List[ProductRow] = []
    for r in rows:
        if r.rating is None or r.price is None:
            continue
        if r.rating < 4.5:
            continue
        if r.price > 10000:
            continue
        if (r.country_of_origin or "").strip().lower() != "россия":
            continue
        out.append(r)
    return out


def main(
    *,
    query: str = DEFAULT_QUERY,
    dest: str = DEFAULT_DEST,
    spp: str = DEFAULT_SPP,
    max_pages: Optional[int] = None,
    max_products: Optional[int] = None,
    concurrency: int = 15,
) -> None:
    started = datetime.now()
    rows = asyncio.run(
        collect_catalog(
            query=query,
            dest=dest,
            spp=spp,
            max_pages=max_pages,
            max_products=max_products,
            concurrency=concurrency,
        )
    )

    filtered = filter_rows(rows)
    ts = started.strftime("%Y%m%d_%H%M%S")
    full_path = f"wb_catalog_{ts}.xlsx"
    filtered_path = f"wb_catalog_filtered_{ts}.xlsx"

    write_xlsx(full_path, rows)
    write_xlsx(filtered_path, filtered)

    print(f"Saved full catalog: {full_path} (rows={len(rows)})")
    print(f"Saved filtered: {filtered_path} (rows={len(filtered)})")


if __name__ == "__main__":
    main(
        query=DEFAULT_QUERY,
        dest=DEFAULT_DEST,
        spp=DEFAULT_SPP,
        max_pages=None,       # например, 3 чтобы ограничить страницы
        max_products=None,    # например, 200 чтобы ограничить общее число товаров
        concurrency=15,
    )

