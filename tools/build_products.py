#!/usr/bin/env python3
"""Собирает app/products.json из сбора Yerevan City и базовой таблицы."""
import json
import re
from pathlib import Path

from generic_foods import GENERIC
from extras import EXTRAS
from local_dishes import LOCAL
from my_dishes import MINE
from yerevan_city_scraper import check_kcal

HERE = Path(__file__).resolve().parent
RAW = HERE / "yc_raw.jsonl"
OUT = HERE / "app" / "data"
OFF = HERE / "off.jsonl"
CHUNK = 55_000  # байт на файл: так каждый файл влезает в одну выкладку на GitHub


def main():
    rows = []
    extra_names = {x[0] for x in EXTRAS}
    off = {}
    if OFF.exists():
        for l in OFF.read_text(encoding="utf-8").splitlines():
            if l.strip():
                o = json.loads(l)
                if o.get("found"):
                    off[o["barcode"]] = o
    seen = set()
    from_off = 0
    with_n = without = 0
    if RAW.exists():
        for line in RAW.read_text(encoding="utf-8").splitlines():
            if not line.strip():
                continue
            r = json.loads(line)
            name = (r.get("name") or "").strip()
            if not name or name in seen or name in extra_names:
                continue
            # масла берём из справочника, а не десятки брендовых позиций
            if re.match(r"^(масло|спред)\b", name.lower()) or "масл" in (r.get("subcategory") or "").lower() and "маслин" not in name.lower():
                continue
            seen.add(name)
            brand = r.get("brand") or ""
            cat = r.get("subcategory") or r.get("category") or ""
            if all(k in r for k in ("kcal", "protein", "fat", "carbs")):
                src = "check" if check_kcal(r) == "check" else "yc"
                rows.append([name, brand, r["kcal"], r["protein"], r["fat"], r["carbs"], src, cat])
                with_n += 1
            elif (r.get("barcode") or "") in off:
                o = off[r["barcode"]]
                rows.append([name, brand, round(o["kcal"], 1), round(o["protein"], 1), round(o["fat"], 1), round(o["carbs"], 1), "off", cat])
                from_off += 1
            else:
                without += 1  # без КБЖУ в базу не берём — только мешают в поиске
    # своё — в конец, чтобы при докачке менялись только последние файлы
    rows += [[n, "", k, p, f, c, "gen", "Базовые продукты"] for n, k, p, f, c in GENERIC]
    rows += [[n, b, k, p, f, c, "ext", "Добавлено по запросу"] for n, b, k, p, f, c, _ in EXTRAS]
    rows += [[n, "", round(4 * p + 9 * f + 4 * c), p, f, c, "dish", "Местное / готовые блюда"] for n, p, f, c in LOCAL]
    rows += [[n, "", k, p, f, c, "my", "Мои блюда"] for n, k, p, f, c in MINE]
    OUT.mkdir(parents=True, exist_ok=True)
    for f in OUT.glob("p*.json"):
        f.unlink()
    parts, cur, size = [], [], 0
    for x in rows:
        line = json.dumps(x, ensure_ascii=False)
        b = len(line.encode()) + 2
        if cur and size + b > CHUNK:
            parts.append(cur); cur, size = [], 0
        cur.append(line); size += b
    if cur:
        parts.append(cur)
    for i, p in enumerate(parts):
        (OUT / f"p{i}.json").write_text("[\n" + ",\n".join(p) + "\n]\n", encoding="utf-8")
    import time
    (OUT / "manifest.json").write_text(json.dumps({"parts": len(parts), "v": int(time.time()), "rows": len(rows)}), encoding="utf-8")
    print(f"{len(rows)} строк в {len(parts)} файлах — базовых {len(GENERIC)}, City с КБЖУ {with_n}, из Open Food Facts {from_off}, без КБЖУ {without}")


if __name__ == "__main__":
    main()
