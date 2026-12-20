#!/usr/bin/env python3
"""
Сбор товаров Yerevan City с КБЖУ.

Что делает:
  1. Обходит продуктовые категории сайта и собирает список товаров.
  2. Открывает карточку каждого товара как обычный браузер и забирает
     название, состав и «Пищевую ценность» (белки, жиры, углеводы, ккал).
  3. Пишет результат в yerevan_city_products.csv (открывается в Excel/Numbers).

Скрипт можно прервать (Ctrl+C) и запустить снова: он продолжит с того места,
где остановился, и не будет заново открывать уже собранные товары.

Запуск:
  python yerevan_city_scraper.py            # всё
  python yerevan_city_scraper.py --limit 20 # пробный прогон на 20 товарах
  python yerevan_city_scraper.py --show     # с видимым окном браузера
"""

import argparse
import os
import asyncio
import csv
import json
import re
import sys
from pathlib import Path

from playwright.async_api import async_playwright

BASE = "https://www.yerevan-city.am"

# Продуктовые категории (номер на сайте → название)
CATEGORIES = {
    1923: "Пекарня",
    2: "Сладости",
    22: "Молочные продукты, мороженое и лед",
    6: "Колбаса и деликатесы",
    1927: "Мясо",
    1924: "Готовая еда",
    7: "Мясо птицы и яйца",
    29: "Полуфабрикаты",
    27: "Рыба и морепродукты",
    1928: "Рыба живая и свежая",
    1926: "Свежие овощи и фрукты",
    25: "Консервы",
    26: "Бакалея",
    38: "Горячие напитки",
    33: "Снэки, семена, кукуруза",
    39: "Безалкогольные напитки",
    40: "Диетическое, здоровое и детское питание",
}

HERE = Path(__file__).resolve().parent
LIST_FILE = HERE / "yc_product_list.json"
RAW_FILE = HERE / "yc_raw.jsonl"
CSV_FILE = HERE / "yerevan_city_products.csv"

PARALLEL_PAGES = int(os.environ.get('PAGES', 3))      # сколько карточек открывать одновременно (не больше, чтобы не нагружать сайт)
PAUSE_BETWEEN = float(os.environ.get('PAUSE', 0.7))     # пауза между карточками в одной вкладке, сек
UA = ("Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")
LANG_INIT = "try{localStorage.setItem('language','2')}catch(e){}"  # 2 = русский на сайте
CTX_ARGS = dict(locale="ru-RU", user_agent=UA, extra_http_headers={"Accept-Language": "ru-RU,ru;q=0.9"})


# ---------------------------------------------------------------- разбор текста

NUM = r"(\d+(?:[.,]\d+)?)"


def _num(s):
    return float(s.replace(",", ".")) if s is not None else None


def _after(keyword_re, text):
    """Первое число, идущее сразу (до ~20 символов) после ключевого слова."""
    m = re.search(keyword_re + r"[^\d]{0,20}?" + NUM, text, re.IGNORECASE)
    return _num(m.group(1)) if m else None


def parse_nutrition(text):
    """Достаёт белки/жиры/углеводы/ккал из свободного текста карточки."""
    if not text:
        return {}
    t = text.replace("\xa0", " ")

    protein = _after(r"(?:белк[^\W\d]*|протеин[^\W\d]*|protein[^\W\d]*|սպիտակուց[^\W\d]*)", t)
    fat = _after(r"(?:жир[^\W\d]*|fat[^\W\d]*|ճարպ[^\W\d]*)", t)
    carbs = _after(r"(?:углевод[^\W\d]*|carbohydrat[^\W\d]*|ածխաջր[^\W\d]*)", t)

    kcal = None
    # «147,0/615,0 ккал/кДж»
    m = re.search(NUM + r"\s*/\s*" + NUM + r"\s*(?:ккал|kcal|կկալ)\s*/\s*(?:кдж|kj|կՋ)", t, re.IGNORECASE)
    if m:
        kcal = _num(m.group(1))
    if kcal is None:
        # «615/147 кДж/ккал»
        m = re.search(NUM + r"\s*/\s*" + NUM + r"\s*(?:кдж|kj|կՋ)\s*/\s*(?:ккал|kcal|կկալ)", t, re.IGNORECASE)
        if m:
            kcal = _num(m.group(2))
    if kcal is None:
        # «147 ккал»
        m = re.search(NUM + r"\s*(?:ккал|кcal|kcal|կկալ)", t, re.IGNORECASE)
        if m:
            kcal = _num(m.group(1))
    if kcal is None:
        # «энергетическая ценность: 147»
        kcal = _after(r"(?:энергетическ[^\W\d]*\s+ценност[^\W\d]*|калорийност[^\W\d]*|էներգետիկ\s+արժեք[^\W\d]*)", t)

    out = {"protein": protein, "fat": fat, "carbs": carbs, "kcal": kcal}
    return {k: v for k, v in out.items() if v is not None}


def check_kcal(n):
    """Сверка: ккал ≈ 4×Б + 9×Ж + 4×У. Возвращает 'ok', 'check' или ''."""
    if not all(k in n for k in ("protein", "fat", "carbs", "kcal")):
        return ""
    calc = 4 * n["protein"] + 9 * n["fat"] + 4 * n["carbs"]
    if n["kcal"] == 0 and calc == 0:
        return "ok"
    diff = abs(calc - n["kcal"])
    return "ok" if diff <= max(25, 0.2 * n["kcal"]) else "check"


SECTION_HEADS = ["Բաղադրությունը", "Ингредиенты", "Состав", "Ingredients"]
SECTION_ENDS = ["Մանրամասներ", "Подробности", "Details", "Похожие продукты", "Similar products"]
DESC_HEADS = ["Նկարագրություն", "Описание", "Description"]


def cut_section(text, heads, ends):
    start = -1
    for h in heads:
        i = text.find(h)
        if i >= 0 and (start < 0 or i < start):
            start = i + len(h)
    if start < 0:
        return ""
    end = len(text)
    for e in ends:
        j = text.find(e, start)
        if 0 <= j < end:
            end = j
    return text[start:end].strip()


def detail_after(text, labels):
    for lab in labels:
        m = re.search(re.escape(lab) + r"\s*\n\s*([^\n]+)", text)
        if m:
            return m.group(1).strip()
    return ""


PRICE_RE = re.compile(r"^\d[\d\s.,]*\s*(?:֏|null|AMD)\s*$")


def parse_header(text):
    """Название и категория из «хлебных крошек»: строки крошек заканчиваются двумя пробелами."""
    raw = text.split("\n")
    crumbs = [i for i, l in enumerate(raw) if (l.endswith("  ") or l.endswith("\xa0")) and l.strip()]
    if not crumbs:
        return "", "", ""
    top_cat = raw[crumbs[0]].strip()
    sub_cat = raw[crumbs[-1]].strip()
    prev = ""
    for l in raw[crumbs[-1] + 1:]:
        l = l.strip()
        if not l:
            continue
        if PRICE_RE.match(l) or re.match(r"^-\d+%$", l):
            return prev, top_cat, sub_cat
        prev = l
    return "", top_cat, sub_cat


# ---------------------------------------------------------------- сбор списка

async def force_russian(ctx):
    """Сайт берёт язык из заголовка content-language (2 = русский)."""
    await ctx.add_init_script(LANG_INIT)

    async def handle(route):
        headers = {**route.request.headers, "content-language": "2"}
        await route.continue_(headers=headers)

    await ctx.route("https://apishopv2.yerevan-city.am/**", handle)

    async def skip(route):
        await route.abort()

    # картинки, шрифты и счётчики не нужны — так страницы грузятся быстрее
    await ctx.route(re.compile(r".*\.(png|jpe?g|gif|webp|svg|woff2?|ttf|otf)(\?.*)?$"), skip)
    await ctx.route(re.compile(r"^https://(?!([a-z0-9-]+\.)?yerevan-city\.am/).*"), skip)


async def collect_category(page, cat_id):
    url = f"{BASE}/shop/products/{cat_id}?all=1"
    await page.goto(url, wait_until="domcontentloaded", timeout=60000)
    await page.wait_for_timeout(3000)
    seen = {}
    stable = 0
    while stable < 4:
        items = await page.evaluate(
            """() => [...document.querySelectorAll('a[href*="/shop/product-details/"]')]
                   .map(a => [a.getAttribute('href').split('/').pop().split('?')[0],
                              a.innerText.trim().replace(/\\s+/g,' ').slice(0,200)])"""
        )
        before = len(seen)
        for pid, name in items:
            if pid.isdigit() and (pid not in seen or (not seen[pid] and name)):
                seen[pid] = name
        stable = stable + 1 if len(seen) == before else 0
        await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        await page.wait_for_timeout(1500)
    return seen


async def build_list(browser):
    if LIST_FILE.exists():
        data = json.loads(LIST_FILE.read_text(encoding="utf-8"))
        print(f"Список товаров уже собран: {len(data)} шт. (удали {LIST_FILE.name}, чтобы собрать заново)")
        return data
    ctx = await browser.new_context(**CTX_ARGS)
    await force_russian(ctx)
    page = await ctx.new_page()
    data = {}
    for cat_id, cat_name in CATEGORIES.items():
        try:
            found = await collect_category(page, cat_id)
        except Exception as e:
            print(f"  ! {cat_name}: ошибка {e}")
            continue
        new = 0
        for pid in found:
            if pid not in data:
                data[pid] = {"category": cat_name}
                new += 1
        print(f"  {cat_name}: {len(found)} товаров (новых {new})")
    await ctx.close()
    LIST_FILE.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    print(f"Всего в списке: {len(data)}")
    return data


# ---------------------------------------------------------------- карточки

async def scrape_product(page, pid):
    url = f"{BASE}/shop/product-details/{pid}"
    await page.goto(url, wait_until="domcontentloaded", timeout=60000)
    # ждём, пока подгрузится блок с подробностями
    try:
        await page.wait_for_function(
            """() => /Մանրամասներ|Подробности|Details|Похожие продукты/.test(document.body.innerText)""",
            timeout=15000,
        )
    except Exception:
        pass
    await page.wait_for_timeout(500)
    text = await page.evaluate("document.body.innerText")
    title = await page.title()
    name, top_cat, sub_cat = parse_header(text)
    if not name:
        name = title.split("|")[0].strip()
    ingredients = cut_section(text, SECTION_HEADS, SECTION_ENDS)
    description = cut_section(text, DESC_HEADS, SECTION_HEADS + SECTION_ENDS)
    nutr = parse_nutrition(ingredients) or parse_nutrition(description)
    return {
        "id": pid,
        "name": name,
        "ingredients": ingredients,
        "description": description,
        "country": detail_after(text, ["Արտադրված է", "Произведено в", "Made in"]),
        "manufacturer": detail_after(text, ["Արտադրող", "Производитель", "Manufacturer"]),
        "brand": detail_after(text, ["Ապրանքանիշը", "Бренд", "Торговая марка", "Brand"]),
        "barcode": detail_after(text, ["Код продукта", "Կոդ", "Code"]),
        "url": url,
        "page_category": top_cat,
        "subcategory": sub_cat,
        **nutr,
    }


async def worker(ctx, queue, done_ids, lock, counter, total, products):
    page = await ctx.new_page()
    while True:
        try:
            pid = queue.get_nowait()
        except asyncio.QueueEmpty:
            break
        rec = None
        for attempt in range(2):
            try:
                rec = await scrape_product(page, pid)
                break
            except Exception as e:
                if attempt == 1:
                    print(f"  ! {pid}: {e}")
                await page.wait_for_timeout(3000)
        if rec:
            rec["category"] = rec.get("page_category") or products[pid]["category"]
            async with lock:
                with RAW_FILE.open("a", encoding="utf-8") as f:
                    f.write(json.dumps(rec, ensure_ascii=False) + "\n")
                done_ids.add(pid)
                counter[0] += 1
                if counter[0] % 25 == 0 or counter[0] == total:
                    print(f"  карточек: {counter[0]}/{total}")
        await page.wait_for_timeout(int(PAUSE_BETWEEN * 1000))
    await page.close()


def write_csv():
    rows = {}
    if RAW_FILE.exists():
        for line in RAW_FILE.read_text(encoding="utf-8").splitlines():
            if line.strip():
                r = json.loads(line)
                rows[r["id"]] = r
    cols = ["id", "name", "category", "subcategory", "kcal", "protein", "fat", "carbs", "check",
            "has_nutrition", "brand", "manufacturer", "country", "barcode", "ingredients", "url"]
    with CSV_FILE.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols, extrasaction="ignore")
        w.writeheader()
        with_n = 0
        for r in rows.values():
            has = all(k in r for k in ("protein", "fat", "carbs", "kcal"))
            with_n += has
            r["has_nutrition"] = "да" if has else ""
            r["check"] = check_kcal(r)
            w.writerow(r)
    print(f"\nГотово: {CSV_FILE.name} — {len(rows)} товаров, из них с КБЖУ: {with_n}")


async def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--limit", type=int, default=0, help="собрать только N карточек (для пробы)")
    ap.add_argument("--show", action="store_true", help="показывать окно браузера (если сайт не отдаёт данные в фоне)")
    args = ap.parse_args()

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=not args.show, **({"executable_path": os.environ["CHROME"]} if os.environ.get("CHROME") else {}))
        print("Шаг 1/2: собираю список товаров по категориям…")
        products = await build_list(browser)

        done_ids = set()
        if RAW_FILE.exists():
            for line in RAW_FILE.read_text(encoding="utf-8").splitlines():
                if line.strip():
                    done_ids.add(json.loads(line)["id"])
        todo = [pid for pid in products if pid not in done_ids]
        if args.limit:
            todo = todo[: args.limit]
        print(f"Шаг 2/2: карточки — уже есть {len(done_ids)}, осталось {len(todo)}")

        queue = asyncio.Queue()
        for pid in todo:
            queue.put_nowait(pid)
        ctx = await browser.new_context(**CTX_ARGS)
        await force_russian(ctx)
        lock = asyncio.Lock()
        counter = [0]
        try:
            await asyncio.gather(*[
                worker(ctx, queue, done_ids, lock, counter, len(todo), products)
                for _ in range(PARALLEL_PAGES)
            ])
        finally:
            await ctx.close()
            await browser.close()
            write_csv()


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        print("\nОстановлено. Запусти снова — продолжит с того же места.")
        write_csv()
        sys.exit(0)
