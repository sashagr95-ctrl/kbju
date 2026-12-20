#!/usr/bin/env python3
"""Дозаполняет КБЖУ по штрихкоду из Open Food Facts для товаров Yerevan City без данных.
Пишет off.jsonl: {barcode, found, kcal, protein, fat, carbs, sugar, fiber, sat_fat, salt}."""
import json
import time
import urllib.request
from pathlib import Path

HERE = Path(__file__).resolve().parent
RAW = HERE / "yc_raw.jsonl"
OUT = HERE / "off.jsonl"
UA = "KBJU-family-app/0.1 (personal nutrition diary)"
DELAY = 0.7  # OFF просит не больше ~100 запросов в минуту на чтение товаров


def real_ean(code):
    return code and code.isdigit() and len(code) in (8, 12, 13) and not code.startswith("2")


def fetch(code):
    url = (f"https://world.openfoodfacts.org/api/v2/product/{code}.json"
           "?fields=product_name,brands,nutriments")
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    try:
        with urllib.request.urlopen(req, timeout=20) as r:
            return json.loads(r.read())
    except urllib.error.HTTPError as e:
        if e.code == 404:
            return {"status": 0}
        raise


def main(loop=False):
    while True:
        done = set()
        if OUT.exists():
            done = {json.loads(l)["barcode"] for l in OUT.read_text(encoding="utf-8").splitlines() if l.strip()}
        todo = []
        for line in RAW.read_text(encoding="utf-8").splitlines():
            if not line.strip():
                continue
            r = json.loads(line)
            code = (r.get("barcode") or "").strip()
            if "kcal" not in r and real_ean(code) and code not in done and code not in todo:
                todo.append(code)
        if not todo:
            if not loop:
                break
            time.sleep(60)
            continue
        for code in todo:
            try:
                d = fetch(code)
            except Exception as e:
                print("ошибка", code, e)
                time.sleep(10)
                continue
            rec = {"barcode": code, "found": False}
            p = d.get("product") if d.get("status") == 1 else None
            n = (p or {}).get("nutriments") or {}
            kcal = n.get("energy-kcal_100g")
            if kcal is None and n.get("energy_100g") is not None:
                kcal = round(n["energy_100g"] / 4.184, 1)
            if p and kcal is not None and all(n.get(k) is not None for k in ("proteins_100g", "fat_100g", "carbohydrates_100g")):
                rec.update(found=True, kcal=kcal, protein=n["proteins_100g"], fat=n["fat_100g"], carbs=n["carbohydrates_100g"],
                           sugar=n.get("sugars_100g"), fiber=n.get("fiber_100g"), sat_fat=n.get("saturated-fat_100g"),
                           salt=n.get("salt_100g"), off_name=p.get("product_name"))
            with OUT.open("a", encoding="utf-8") as f:
                f.write(json.dumps(rec, ensure_ascii=False) + "\n")
            time.sleep(DELAY)
        if not loop:
            break


if __name__ == "__main__":
    import sys
    main(loop="--loop" in sys.argv)
