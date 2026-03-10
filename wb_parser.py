"""
Парсер Wildberries — «пальто из натуральной шерсти»
Версия 3: страна/характеристики/описание берутся из card.json на basket-серверах

pip install requests openpyxl
"""

import requests
import time
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─── Настройки ────────────────────────────────────────────────────────────────
QUERY         = "пальто из натуральной шерсти"
PAGES         = 5        # страниц поиска (100 × 5 = 500 товаров)
DELAY         = 0.5      # пауза между запросами
CARD_WORKERS  = 20       # сколько card.json грузить подряд перед паузой

SEARCH_URL = "https://search.wb.ru/exactmatch/ru/common/v18/search"

HEADERS = {
    "User-Agent":      "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Accept":          "*/*",
    "Accept-Language": "ru-RU,ru;q=0.9",
    "Origin":          "https://www.wildberries.ru",
    "Referer":         "https://www.wildberries.ru/",
}

session = requests.Session()
session.headers.update(HEADERS)


# ─── Basket helper ────────────────────────────────────────────────────────────
def _basket(vol: int) -> str:
    for thr, h in [
        (143,"basket-01"),(287,"basket-02"),(431,"basket-03"),
        (719,"basket-04"),(1007,"basket-05"),(1061,"basket-06"),
        (1115,"basket-07"),(1169,"basket-08"),(1313,"basket-09"),
        (1601,"basket-10"),(1655,"basket-11"),(1919,"basket-12"),
        (2045,"basket-13"),(2189,"basket-14"),(2405,"basket-15"),
        (2621,"basket-16"),(2837,"basket-17"),(3053,"basket-18"),
    ]:
        if vol <= thr: return h
    return "basket-19"

def card_json_url(nm_id: int) -> str:
    nm   = str(nm_id)
    vol  = nm[:4] if len(nm) >= 9 else nm[:3] if len(nm) >= 6 else nm[:2]
    part = nm[:6] if len(nm) >= 9 else nm[:5] if len(nm) >= 6 else nm[:4]
    bk   = _basket(int(vol))
    return f"https://{bk}.wbbasket.ru/vol{vol}/part{part}/{nm}/info/ru/card.json"

def image_urls(nm_id: int) -> str:
    nm   = str(nm_id)
    vol  = nm[:4] if len(nm) >= 9 else nm[:3] if len(nm) >= 6 else nm[:2]
    part = nm[:6] if len(nm) >= 9 else nm[:5] if len(nm) >= 6 else nm[:4]
    bk   = _basket(int(vol))
    return ", ".join(
        f"https://{bk}.wbbasket.ru/vol{vol}/part{part}/{nm}/images/big/{i}.webp"
        for i in range(1, 4)
    )


# ─── Retry GET ────────────────────────────────────────────────────────────────
def get_json(url, params=None, retries=3, wait=35):
    for attempt in range(retries):
        try:
            r = session.get(url, params=params, timeout=15)
            if r.status_code == 429:
                print(f"  [429] Ждём {wait} сек…")
                time.sleep(wait)
                continue
            if r.status_code in (404, 400):
                return None
            r.raise_for_status()
            return r.json()
        except Exception as e:
            if attempt < retries - 1:
                time.sleep(3)
    return None


# ─── Поиск ────────────────────────────────────────────────────────────────────
def search_page(query, page):
    data = get_json(SEARCH_URL, params={
        "appType": 1, "curr": "rub", "dest": -1257786, "lang": "ru",
        "page": page, "query": query, "resultset": "catalog",
        "sort": "popular", "spp": 30, "suppressSpellcheck": "false",
    })
    if not data:
        return []
    items = data.get("data", {}).get("products") or data.get("products") or []
    print(f"    стр.{page}: {len(items)} товаров")
    return items


# ─── card.json — содержит описание, характеристики, страну ───────────────────
def fetch_card_json(nm_id: int) -> dict:
    """
    Возвращает dict с ключами:
      description, grouped_options (характеристики), country
    """
    url  = card_json_url(nm_id)
    data = get_json(url)
    if not data:
        return {}

    result = {}

    # Описание
    result["description"] = data.get("description", "")

    # Характеристики: data["grouped_options"] — список групп
    # каждая группа: {"name": "...", "options": [{"name":"..","value":".."}]}
    chars = {}
    for group in data.get("grouped_options", []):
        for opt in group.get("options", []):
            n = opt.get("name",""); v = opt.get("value","")
            if n:
                chars[n] = v
    # Также пробуем data["options"] (плоский список)
    for opt in data.get("options", []):
        n = opt.get("name",""); v = opt.get("value","")
        if n and n not in chars:
            chars[n] = v

    result["chars"] = chars
    result["country"] = (
        chars.get("Страна производства")
        or chars.get("Страна изготовитель")
        or ""
    )
    return result


# ─── Сборка строки ────────────────────────────────────────────────────────────
def build_row(p: dict, card: dict) -> dict:
    nm_id = p.get("id", "")

    # Цена (в kopecks → rubles)
    price = 0
    for size in p.get("sizes", []):
        raw = size.get("price", {}).get("product") or size.get("price", {}).get("basic") or 0
        if raw:
            price = round(raw / 100, 2)
            break
    if not price:
        raw = p.get("salePriceU") or p.get("priceU") or 0
        price = round(raw / 100, 2)

    # Размеры
    sizes_str = ", ".join(
        str(s.get("name") or s.get("origName","")).strip()
        for s in p.get("sizes",[])
        if str(s.get("name") or s.get("origName","")).strip() not in ("","0")
    )

    # Остатки
    stocks = p.get("totalQuantity") or sum(
        st.get("qty",0)
        for s in p.get("sizes",[])
        for st in s.get("stocks",[])
    )

    # Из card.json
    description = card.get("description","")
    chars       = card.get("chars", {})
    chars_str   = "; ".join(f"{k}: {v}" for k,v in chars.items())
    country     = card.get("country","")

    supplier_id = p.get("supplierId","")
    seller_name = p.get("supplier","") or p.get("brand","")
    seller_link = f"https://www.wildberries.ru/seller/{supplier_id}" if supplier_id else ""

    return {
        "Ссылка на товар":     f"https://www.wildberries.ru/catalog/{nm_id}/detail.aspx",
        "Артикул":             nm_id,
        "Название":            p.get("name",""),
        "Цена (руб.)":         price,
        "Описание":            description,
        "Изображения":         image_urls(nm_id) if nm_id else "",
        "Характеристики":      chars_str,
        "Страна производства": country,
        "Название селлера":    seller_name,
        "Ссылка на селлера":   seller_link,
        "Размеры":             sizes_str,
        "Остатки":             stocks,
        "Рейтинг":             p.get("reviewRating") or p.get("rating") or 0,
        "Количество отзывов":  p.get("feedbacks", 0),
    }


# ─── XLSX ─────────────────────────────────────────────────────────────────────
COLUMNS = [
    "Ссылка на товар","Артикул","Название","Цена (руб.)","Описание",
    "Изображения","Характеристики","Страна производства",
    "Название селлера","Ссылка на селлера","Размеры","Остатки",
    "Рейтинг","Количество отзывов",
]
COL_W = {
    "Ссылка на товар":32,"Артикул":12,"Название":42,"Цена (руб.)":13,
    "Описание":50,"Изображения":60,"Характеристики":65,
    "Страна производства":22,"Название селлера":26,"Ссылка на селлера":34,
    "Размеры":32,"Остатки":10,"Рейтинг":10,"Количество отзывов":16,
}
LINK_COLS = {"Ссылка на товар","Ссылка на селлера"}
BORDER = Border(**{s: Side(style="thin", color="CCCCCC") for s in ("left","right","top","bottom")})

def write_xlsx(rows, path, sheet, color):
    wb = Workbook(); ws = wb.active
    ws.title = sheet; ws.sheet_view.showGridLines = False
    hf    = PatternFill("solid", fgColor=color)
    hfont = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    cfont = Font(name="Arial", size=9)
    lfont = Font(name="Arial", size=9, color="1565C0", underline="single")

    for ci, col in enumerate(COLUMNS, 1):
        c = ws.cell(row=1, column=ci, value=col)
        c.font=hfont; c.fill=hf; c.border=BORDER
        c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
        ws.column_dimensions[get_column_letter(ci)].width = COL_W.get(col,20)
    ws.row_dimensions[1].height = 36

    for ri, row in enumerate(rows, 2):
        for ci, col in enumerate(COLUMNS, 1):
            val = row.get(col,"")
            c = ws.cell(row=ri, column=ci, value=val)
            c.border=BORDER; c.alignment=Alignment(vertical="top",wrap_text=True)
            if col in LINK_COLS and isinstance(val,str) and val.startswith("http"):
                c.font=lfont; c.hyperlink=val
            else:
                c.font=cfont
        ws.row_dimensions[ri].height = 60

    ws.freeze_panes="A2"
    ws.auto_filter.ref=f"A1:{get_column_letter(len(COLUMNS))}{len(rows)+1}"
    wb.save(path)
    print(f"  ✅ {path}  ({len(rows)} строк)")


# ─── Main ─────────────────────────────────────────────────────────────────────
def main():
    print("="*60)
    print(f"Wildberries: «{QUERY}»")
    print("="*60)

    # 1. Поиск
    search_products = []
    for page in range(1, PAGES+1):
        print(f"  Страница {page}/{PAGES}…")
        items = search_page(QUERY, page)
        if not items:
            print("  Страниц больше нет.")
            break
        search_products.extend(items)
        time.sleep(DELAY)

    nm_ids = [p["id"] for p in search_products if p.get("id")]
    print(f"\nАртикулов найдено: {len(nm_ids)}")
    if not nm_ids:
        print("❌ Ничего не найдено.")
        return

    # 2. Загрузка card.json для каждого товара (описание + характеристики + страна)
    print(f"\nЗагружаем card.json ({len(nm_ids)} товаров)…")
    print("  (это займёт несколько минут, ~0.5 сек на товар)")
    card_data = {}
    for i, nm in enumerate(nm_ids, 1):
        card_data[nm] = fetch_card_json(nm)
        if i % 50 == 0:
            # Считаем сколько стран получили
            countries = set(card_data[n].get("country","") for n in list(card_data)[:i] if card_data[n].get("country"))
            print(f"  [{i}/{len(nm_ids)}] стран найдено примеров: {len(countries)}, пример: {next(iter(countries),'-')}")
        if i % CARD_WORKERS == 0:
            time.sleep(DELAY)

    # Диагностика стран
    all_countries = sorted(set(
        card_data[n].get("country","").strip()
        for n in nm_ids
        if card_data[n].get("country","").strip()
    ))
    print(f"\nУникальные страны в данных: {all_countries[:20]}")

    # 3. Сборка строк
    rows = [build_row(p, card_data.get(p["id"], {})) for p in search_products if p.get("id")]
    print(f"Строк собрано: {len(rows)}")

    # 4. Полный каталог
    write_xlsx(rows, "wb_catalog_palto_sherst.xlsx", "Каталог WB", "1F4E79")

    # 5. Выборка: рейтинг ≥ 4.5, цена ≤ 10000, страна = Россия
    filtered = [
        r for r in rows
        if float(r.get("Рейтинг") or 0) >= 4.5
        and float(r.get("Цена (руб.)") or 0) <= 10000
        and "россия" in str(r.get("Страна производства","")).lower()
    ]
    print(f"Отфильтровано: {len(filtered)} (рейтинг≥4.5, цена≤10000, страна=Россия)")
    write_xlsx(filtered, "wb_filtered_palto_sherst.xlsx", "Выборка ≥4.5 ≤10000 RU", "1B5E20")
    print("\n✅ Готово!")

if __name__ == "__main__":
    main()
