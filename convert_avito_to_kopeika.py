#!/usr/bin/env python3
"""
Конвертация файла автозагрузки Авито (XLSX) в формат XML для площадки Копейка.

Правила Копейки: https://kopeika.shop/listings/auto-upload
Правила Авито:   https://www.avito.ru/autoload/documentation/templates

Маппинг категорий Авито → Копейка (используется точное название категории):
  Авито Category / GoodsType              → Копейка Category
  ---------------------------------------------------------------
  Одежда, обувь, аксессуары / Мужская одежда     → Мужская одежда
  Одежда, обувь, аксессуары / Женская одежда     → Женская одежда
  Одежда, обувь, аксессуары / Мужская обувь      → Мужская обувь
  Одежда, обувь, аксессуары / Женская обувь      → Женская обувь
  Одежда, обувь, аксессуары / Аксессуары         → Аксессуары
  Одежда, обувь, аксессуары / Сумки, рюкзаки...  → Сумки, рюкзаки и чемоданы
  Часы и украшения / Бижутерия               → Бижутерия
  Часы и украшения / Часы                    → Часы
  Часы и украшения / Ювелирные изделия       → Ювелирные изделия
  Товары для детей и игрушки / Игрушки       → Игрушки
  Телефоны / Мобильные телефоны             → Мобильные телефоны (→ Электроника)
  Коллекционирование / Игры                 → Коллекционирование
"""

import re
import sys
import xml.etree.ElementTree as ET
from xml.dom import minidom

import openpyxl

INPUT_FILE = "9459086_2025-12-24T19_40_01Z.xlsx"
OUTPUT_FILE = "kopeika_upload.xml"

# Маппинг (avito_category, avito_goods_type) → название категории для Копейки.
# Копейка принимает точное название подкатегории.
CATEGORY_MAP = {
    ("Одежда, обувь, аксессуары", "Мужская одежда"):         "Мужская одежда",
    ("Одежда, обувь, аксессуары", "Женская одежда"):         "Женская одежда",
    ("Одежда, обувь, аксессуары", "Мужская обувь"):          "Мужская обувь",
    ("Одежда, обувь, аксессуары", "Женская обувь"):          "Женская обувь",
    ("Одежда, обувь, аксессуары", "Аксессуары"):             "Аксессуары",
    ("Одежда, обувь, аксессуары", "Сумки, рюкзаки и чемоданы"): "Сумки, рюкзаки и чемоданы",
    ("Часы и украшения",          "Бижутерия"):              "Бижутерия",
    ("Часы и украшения",          "Часы"):                   "Часы",
    ("Часы и украшения",          "Ювелирные изделия"):      "Ювелирные изделия",
    ("Товары для детей и игрушки", "Игрушки"):               "Игрушки",
    ("Телефоны",                   "Мобильные телефоны"):    "Мобильные телефоны",
    ("Коллекционирование",         "Игры"):                  "Коллекционирование",
}

# Резервный маппинг только по avito_category
CATEGORY_FALLBACK = {
    "Одежда, обувь, аксессуары": "Одежда, обувь, аксессуары",
    "Часы и украшения":           "Часы и украшения",
    "Товары для детей и игрушки": "Товары для детей и игрушки",
    "Телефоны":                   "Мобильные телефоны",
    "Коллекционирование":         "Коллекционирование",
}


def strip_html(text: str) -> str:
    """Удалить HTML-теги из строки и нормализовать пробелы."""
    if not text:
        return ""
    text = re.sub(r"<[^>]+>", " ", str(text))
    text = re.sub(r"\s+", " ", text).strip()
    return text


def get_category(avito_cat: str, goods_type: str) -> str:
    avito_cat = (avito_cat or "").strip()
    goods_type = (goods_type or "").strip()
    result = CATEGORY_MAP.get((avito_cat, goods_type))
    if result:
        return result
    result = CATEGORY_FALLBACK.get(avito_cat)
    if result:
        return result
    # Если ничего не нашли — возвращаем GoodsType или Category как есть
    return goods_type or avito_cat


def parse_images(image_urls_raw: str) -> list:
    """Разобрать поле ImageUrls — разделители: ' | ' или '|' или перенос строки."""
    if not image_urls_raw:
        return []
    parts = re.split(r"\s*\|\s*|\n", str(image_urls_raw))
    return [p.strip() for p in parts if p.strip()]


def parse_price(price_raw) -> str:
    """Вернуть цену как целое число (строка). Если невалидно — '0'."""
    if price_raw is None:
        return "0"
    try:
        return str(int(float(str(price_raw).replace(",", ".").replace(" ", ""))))
    except (ValueError, TypeError):
        return "0"


def build_xml(rows: list, headers: list) -> str:
    h = {name: idx for idx, name in enumerate(headers)}

    root = ET.Element("Ads")

    skipped = 0
    converted = 0

    for row in rows:
        def cell(col_name):
            idx = h.get(col_name)
            if idx is None:
                return None
            v = row[idx]
            return None if v is None else str(v)

        ad_id    = cell("Id")
        title    = cell("Title")
        price    = parse_price(cell("Price"))
        desc_raw = cell("Description")
        address  = cell("Address")
        images   = parse_images(cell("ImageUrls"))
        avito_cat = cell("Category") or ""
        goods_type = cell("GoodsType") or ""

        description = strip_html(desc_raw)

        # Проверка обязательных полей
        if not title or not address or not images:
            skipped += 1
            continue

        category = get_category(avito_cat, goods_type)

        ad_el = ET.SubElement(root, "Ad")

        if ad_id:
            ET.SubElement(ad_el, "Id").text = ad_id

        ET.SubElement(ad_el, "Title").text = title
        ET.SubElement(ad_el, "Category").text = category
        ET.SubElement(ad_el, "Price").text = price
        ET.SubElement(ad_el, "Description").text = description

        addresses_el = ET.SubElement(ad_el, "Addresses")
        ET.SubElement(addresses_el, "Address").text = address

        images_el = ET.SubElement(ad_el, "Images")
        for url in images:
            img_el = ET.SubElement(images_el, "Image")
            img_el.set("url", url)

        converted += 1

    xml_str = ET.tostring(root, encoding="unicode")
    pretty = minidom.parseString(xml_str).toprettyxml(indent="  ", encoding=None)
    # minidom добавляет XML-декларацию без encoding — заменим на правильную
    pretty = '<?xml version="1.0" encoding="UTF-8"?>\n' + "\n".join(pretty.split("\n")[1:])

    print(f"Конвертировано: {converted} объявлений")
    print(f"Пропущено (нет обязательных полей): {skipped}")
    return pretty


def main():
    print(f"Читаем {INPUT_FILE} ...")
    wb = openpyxl.load_workbook(INPUT_FILE, read_only=True)
    ws = wb.active
    all_rows = list(ws.iter_rows(values_only=True))
    headers = list(all_rows[0])
    data_rows = all_rows[1:]
    print(f"Всего строк с данными: {len(data_rows)}")

    xml_content = build_xml(data_rows, headers)

    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        f.write(xml_content)

    print(f"Готово! Файл сохранён: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
