#!/usr/bin/env python3
"""
Конвертер файла автозагрузки Авито (XML или XLSX) в XML-формат Копейки (kopeika.shop).

Использование:
    python convert_avito_to_kopeika.py avito_file.xlsx [-o kopeika_output.xml]
    python convert_avito_to_kopeika.py avito_file.xml  [-o kopeika_output.xml]

Если выходной файл не указан, результат сохраняется как
<имя_входного_файла>_kopeika.xml в ту же директорию.
"""

import argparse
import os
import re
import sys
import xml.etree.ElementTree as ET
from xml.dom import minidom


AVITO_TO_KOPEIKA_CATEGORY = {
    "Транспорт": "Транспорт",
    "Автомобили": "Транспорт",
    "Мотоциклы и мототехника": "Транспорт",
    "Грузовики и спецтехника": "Транспорт",
    "Водный транспорт": "Транспорт",
    "Запчасти и аксессуары": "Транспорт",

    "Недвижимость": "Недвижимость",
    "Квартиры": "Недвижимость",
    "Комнаты": "Недвижимость",
    "Дома, дачи, коттеджи": "Недвижимость",
    "Земельные участки": "Недвижимость",
    "Гаражи и машиноместа": "Недвижимость",
    "Коммерческая недвижимость": "Недвижимость",
    "Недвижимость за рубежом": "Недвижимость",

    "Работа": "Работа",
    "Вакансии": "Работа",
    "Резюме": "Работа",

    "Услуги": "Услуги",

    "Личные вещи": "Личные вещи",
    "Одежда, обувь, аксессуары": "Личные вещи",
    "Детская одежда и обувь": "Личные вещи",
    "Часы и украшения": "Личные вещи",

    "Для дома и дачи": "Для дома и дачи",
    "Бытовая техника": "Для дома и дачи",
    "Мебель и интерьер": "Для дома и дачи",
    "Посуда и товары для кухни": "Для дома и дачи",
    "Продукты питания": "Для дома и дачи",
    "Ремонт и строительство": "Для дома и дачи",
    "Растения": "Для дома и дачи",
    "Бытовая химия": "Для дома и дачи",

    "Бытовая электроника": "Для дома и дачи",
    "Аудио и видео": "Для дома и дачи",
    "Игры, приставки и программы": "Для дома и дачи",
    "Настольные компьютеры": "Для дома и дачи",
    "Ноутбуки": "Для дома и дачи",
    "Оргтехника и расходники": "Для дома и дачи",
    "Планшеты и электронные книги": "Для дома и дачи",
    "Телефоны": "Для дома и дачи",
    "Товары для компьютера": "Для дома и дачи",
    "Фототехника": "Для дома и дачи",

    "Хобби и отдых": "Для дома и дачи",
    "Билеты и путешествия": "Для дома и дачи",
    "Велосипеды": "Для дома и дачи",
    "Книги и журналы": "Для дома и дачи",
    "Коллекционирование": "Для дома и дачи",
    "Музыкальные инструменты": "Для дома и дачи",
    "Охота и рыбалка": "Для дома и дачи",
    "Спорт и отдых": "Для дома и дачи",

    "Животные": "Животные",
    "Собаки": "Животные",
    "Кошки": "Животные",
    "Птицы": "Животные",
    "Аквариум": "Животные",
    "Другие животные": "Животные",
    "Товары для животных": "Животные",

    "Готовый бизнес и оборудование": "Готовый бизнес и оборудование",
    "Готовый бизнес": "Готовый бизнес и оборудование",
    "Оборудование для бизнеса": "Готовый бизнес и оборудование",

    "Красота и здоровье": "Красота и здоровье",
    "Предметы ухода": "Красота и здоровье",
    "Медицинские товары": "Красота и здоровье",

    "Товары для детей и игрушки": "Товары для детей и игрушки",
    "Детские коляски": "Товары для детей и игрушки",
    "Детские автокресла": "Товары для детей и игрушки",
    "Детская мебель": "Товары для детей и игрушки",
    "Игрушки": "Товары для детей и игрушки",
    "Товары для кормления": "Товары для детей и игрушки",
    "Товары для купания": "Товары для детей и игрушки",
    "Товары для школы": "Товары для детей и игрушки",
}


def clean_html(text: str) -> str:
    """Remove HTML tags and normalize whitespace."""
    if not text:
        return ""
    text = re.sub(r"<[^>]+>", " ", text)
    text = text.replace("\xa0", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def clean_price(price_val) -> str:
    """Extract integer price from possibly formatted value."""
    if price_val is None:
        return "0"
    if isinstance(price_val, (int, float)):
        return str(int(price_val))
    digits = re.sub(r"[^\d]", "", str(price_val))
    return digits if digits else "0"


def prettify_xml(element: ET.Element) -> str:
    """Return a pretty-printed UTF-8 XML string."""
    rough = ET.tostring(element, encoding="unicode")
    parsed = minidom.parseString(rough)
    pretty = parsed.toprettyxml(indent="  ", encoding=None)
    lines = pretty.split("\n")
    result_lines = []
    for line in lines:
        if line.strip() == '<?xml version="1.0" ?>':
            result_lines.append('<?xml version="1.0" encoding="UTF-8"?>')
        elif line.strip():
            result_lines.append(line)
    return "\n".join(result_lines) + "\n"


# ---------------------------------------------------------------------------
# XML input helpers
# ---------------------------------------------------------------------------

def get_text(element: ET.Element, tag: str, default: str = "") -> str:
    child = element.find(tag)
    if child is not None and child.text:
        return child.text.strip()
    return default


def build_address_from_xml(ad_element: ET.Element) -> list[str]:
    address_tag = ad_element.find("Address")
    if address_tag is not None and address_tag.text and address_tag.text.strip():
        return [address_tag.text.strip()]

    parts, seen = [], set()
    for tag in ("Region", "City", "District", "Street"):
        el = ad_element.find(tag)
        if el is not None and el.text and el.text.strip():
            val = el.text.strip()
            if val.lower() not in seen:
                seen.add(val.lower())
                parts.append(val)
    return [", ".join(parts)] if parts else ["Россия"]


def convert_ad_from_xml(avito_ad: ET.Element) -> ET.Element:
    """Convert a single Avito <Ad> XML element to Kopeika format."""
    kopeika_ad = ET.Element("Ad")

    ad_id = get_text(avito_ad, "Id")
    if ad_id:
        ET.SubElement(kopeika_ad, "Id").text = ad_id

    title = get_text(avito_ad, "Title") or get_text(avito_ad, "Description", "Без названия")[:100]
    ET.SubElement(kopeika_ad, "Title").text = title

    avito_cat = get_text(avito_ad, "Category")
    ET.SubElement(kopeika_ad, "Category").text = AVITO_TO_KOPEIKA_CATEGORY.get(avito_cat, avito_cat)

    ET.SubElement(kopeika_ad, "Price").text = clean_price(get_text(avito_ad, "Price", "0"))

    desc = clean_html(get_text(avito_ad, "Description")) or title
    ET.SubElement(kopeika_ad, "Description").text = desc

    addresses_el = ET.SubElement(kopeika_ad, "Addresses")
    for addr in build_address_from_xml(avito_ad):
        ET.SubElement(addresses_el, "Address").text = addr

    avito_images = avito_ad.find("Images")
    if avito_images is not None:
        images_el = ET.SubElement(kopeika_ad, "Images")
        for img in avito_images.findall("Image"):
            url = img.get("url", "")
            if url:
                ET.SubElement(images_el, "Image").set("url", url)

    return kopeika_ad


def convert_xml_file(input_path: str, output_path: str) -> dict:
    tree = ET.parse(input_path)
    root = tree.getroot()
    kopeika_root = ET.Element("Ads")
    stats = {"total": 0, "converted": 0, "skipped": 0, "categories": {}}

    ad_elements = root.findall("Ad") or root.findall(".//Ad")
    for avito_ad in ad_elements:
        stats["total"] += 1
        try:
            kopeika_root.append(convert_ad_from_xml(avito_ad))
            stats["converted"] += 1
            cat = get_text(avito_ad, "Category", "Без категории")
            mapped = AVITO_TO_KOPEIKA_CATEGORY.get(cat, cat)
            key = f"{cat} -> {mapped}"
            stats["categories"][key] = stats["categories"].get(key, 0) + 1
        except Exception as e:
            stats["skipped"] += 1
            print(f"  [!] Ошибка Id={get_text(avito_ad, 'Id', '?')}: {e}", file=sys.stderr)

    with open(output_path, "w", encoding="utf-8") as f:
        f.write(prettify_xml(kopeika_root))
    return stats


# ---------------------------------------------------------------------------
# XLSX input helpers
# ---------------------------------------------------------------------------

def convert_xlsx_file(input_path: str, output_path: str) -> dict:
    try:
        import openpyxl
    except ImportError:
        print("Для работы с XLSX установите openpyxl: pip install openpyxl", file=sys.stderr)
        sys.exit(1)

    wb = openpyxl.load_workbook(input_path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]

    headers = None
    kopeika_root = ET.Element("Ads")
    stats = {"total": 0, "converted": 0, "skipped": 0, "categories": {}}

    for row_idx, row in enumerate(ws.iter_rows(values_only=True)):
        if row_idx == 0:
            headers = [str(h) if h else f"col_{i}" for i, h in enumerate(row)]
            continue

        stats["total"] += 1
        row_dict = {}
        for i, val in enumerate(row):
            if i < len(headers) and val is not None:
                row_dict[headers[i]] = val

        try:
            kopeika_ad = convert_ad_from_xlsx_row(row_dict)
            kopeika_root.append(kopeika_ad)
            stats["converted"] += 1

            cat = str(row_dict.get("Category", "Без категории"))
            mapped = AVITO_TO_KOPEIKA_CATEGORY.get(cat, cat)
            key = f"{cat} -> {mapped}"
            stats["categories"][key] = stats["categories"].get(key, 0) + 1
        except Exception as e:
            stats["skipped"] += 1
            ad_id = row_dict.get("Id", "?")
            print(f"  [!] Ошибка Id={ad_id}: {e}", file=sys.stderr)

    wb.close()

    with open(output_path, "w", encoding="utf-8") as f:
        f.write(prettify_xml(kopeika_root))
    return stats


def convert_ad_from_xlsx_row(row: dict) -> ET.Element:
    """Convert a single Avito XLSX row (dict) to Kopeika <Ad> element."""
    kopeika_ad = ET.Element("Ad")

    ad_id = row.get("Id")
    if ad_id is not None:
        ET.SubElement(kopeika_ad, "Id").text = str(int(ad_id)) if isinstance(ad_id, float) else str(ad_id)

    title = str(row.get("Title", "")) or str(row.get("Description", "Без названия"))[:100]
    ET.SubElement(kopeika_ad, "Title").text = title.strip()

    avito_cat = str(row.get("Category", ""))
    ET.SubElement(kopeika_ad, "Category").text = AVITO_TO_KOPEIKA_CATEGORY.get(avito_cat, avito_cat)

    ET.SubElement(kopeika_ad, "Price").text = clean_price(row.get("Price"))

    desc = clean_html(str(row.get("Description", ""))) or title.strip()
    ET.SubElement(kopeika_ad, "Description").text = desc

    address = str(row.get("Address", "")).strip()
    if not address:
        parts, seen = [], set()
        for field in ("Region", "City", "District", "Street"):
            val = row.get(field)
            if val:
                val = str(val).strip()
                if val.lower() not in seen:
                    seen.add(val.lower())
                    parts.append(val)
        address = ", ".join(parts) if parts else "Россия"

    addresses_el = ET.SubElement(kopeika_ad, "Addresses")
    ET.SubElement(addresses_el, "Address").text = address

    image_urls_raw = row.get("ImageUrls", "")
    if image_urls_raw:
        urls = [u.strip() for u in str(image_urls_raw).split("|") if u.strip()]
        if urls:
            images_el = ET.SubElement(kopeika_ad, "Images")
            for url in urls:
                ET.SubElement(images_el, "Image").set("url", url)

    return kopeika_ad


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Конвертер автозагрузки Авито (XML/XLSX) → Копейка (kopeika.shop)"
    )
    parser.add_argument("input_file", help="Путь к файлу автозагрузки Авито (XML или XLSX)")
    parser.add_argument("-o", "--output", help="Путь к выходному XML для Копейки", default=None)
    args = parser.parse_args()

    if not os.path.isfile(args.input_file):
        print(f"Ошибка: файл '{args.input_file}' не найден.", file=sys.stderr)
        sys.exit(1)

    if args.output:
        output_path = args.output
    else:
        base, _ = os.path.splitext(args.input_file)
        output_path = f"{base}_kopeika.xml"

    ext = os.path.splitext(args.input_file)[1].lower()
    is_xlsx = ext in (".xlsx", ".xls")

    print(f"Входной формат: {'XLSX (Excel)' if is_xlsx else 'XML'}")
    print(f"Конвертация: {args.input_file} → {output_path}")
    print()

    if is_xlsx:
        stats = convert_xlsx_file(args.input_file, output_path)
    else:
        stats = convert_xml_file(args.input_file, output_path)

    print("Готово!")
    print(f"  Всего объявлений в исходном файле: {stats['total']}")
    print(f"  Успешно сконвертировано:            {stats['converted']}")
    if stats["skipped"]:
        print(f"  Пропущено (ошибки):                {stats['skipped']}")
    print()
    print("Маппинг категорий:")
    for mapping, count in sorted(stats["categories"].items()):
        print(f"  {mapping}: {count} шт.")
    print()
    print(f"Файл для загрузки на Копейку: {output_path}")


if __name__ == "__main__":
    main()
