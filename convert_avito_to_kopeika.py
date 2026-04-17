#!/usr/bin/env python3
"""
Конвертер XML-файла автозагрузки Авито в формат Копейки (kopeika.shop).

Использование:
    python convert_avito_to_kopeika.py avito_file.xml [-o kopeika_output.xml]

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

KOPEIKA_CATEGORIES = [
    "Готовый бизнес и оборудование",
    "Для дома и дачи",
    "Животные",
    "Красота и здоровье",
    "Личные вещи",
]

AVITO_ONLY_FIELDS = {
    "AvitoId",
    "AvitoStatus",
    "AvitoDateEnd",
    "DateBegin",
    "DateEnd",
    "ListingFee",
    "AdStatus",
    "ContactMethod",
    "ManagerName",
    "ContactPhone",
    "EMail",
    "CompanyName",
    "AllowEmail",
    "Promo",
    "PromoAutoOptions",
    "PromoManualOptions",
    "PromoPeriod",
    "PromoBid",
    "VideoURL",
    "PropertyRights",
    "LeaseCommissionSize",
    "LeaseDeposit",
    "BuildingClass",
    "OperationType",
    "ObjectType",
    "Floors",
    "Floor",
    "HouseType",
    "WallsType",
    "Rooms",
    "Square",
    "LivingSpace",
    "KitchenSpace",
    "Renovation",
    "BalconyOrLoggia",
    "Bathroom",
    "Decoration",
    "Subway",
    "Region",
    "City",
    "District",
    "Street",
    "Latitude",
    "Longitude",
    "GoodsType",
    "GoodsSubType",
    "AdType",
    "Condition",
    "Availability",
    "Brand",
    "Model",
    "Generation",
    "Modification",
    "BodyType",
    "EngineType",
    "Drivetrain",
    "Transmission",
    "SteeringWheel",
    "Color",
    "Mileage",
    "Year",
    "Power",
    "EngineSize",
    "VIN",
    "OwnersCount",
    "PTS",
    "CustomsClearedStatus",
    "DamageType",
    "TypeOfTrade",
    "LeasingType",
    "Size",
    "Material",
    "Make",
    "Apparel",
    "GoodsCondition",
    "ProductType",
    "SalaryFrom",
    "SalaryTo",
    "WorkSchedule",
    "Experience",
    "Employment",
}


def build_address(ad_element: ET.Element) -> list[str]:
    """
    Construct address strings from various Avito address fields.
    Returns a list of address strings.
    """
    address_tag = ad_element.find("Address")
    if address_tag is not None and address_tag.text and address_tag.text.strip():
        return [address_tag.text.strip()]

    parts = []
    seen = set()
    for tag in ("Region", "City", "District", "Street"):
        el = ad_element.find(tag)
        if el is not None and el.text and el.text.strip():
            val = el.text.strip()
            normalized = val.lower()
            if normalized not in seen:
                seen.add(normalized)
                parts.append(val)

    if parts:
        return [", ".join(parts)]

    return ["Россия"]


def get_text(element: ET.Element, tag: str, default: str = "") -> str:
    child = element.find(tag)
    if child is not None and child.text:
        return child.text.strip()
    return default


def clean_price(price_str: str) -> str:
    """Extract integer price from possibly formatted string."""
    if not price_str:
        return "0"
    digits = re.sub(r"[^\d]", "", price_str)
    return digits if digits else "0"


def convert_ad(avito_ad: ET.Element) -> ET.Element:
    """Convert a single Avito <Ad> element to Kopeika format."""
    kopeika_ad = ET.Element("Ad")

    ad_id = get_text(avito_ad, "Id")
    if ad_id:
        id_el = ET.SubElement(kopeika_ad, "Id")
        id_el.text = ad_id

    title = get_text(avito_ad, "Title")
    if not title:
        title = get_text(avito_ad, "Description", "Без названия")[:100]
    title_el = ET.SubElement(kopeika_ad, "Title")
    title_el.text = title

    avito_category = get_text(avito_ad, "Category")
    kopeika_category = AVITO_TO_KOPEIKA_CATEGORY.get(avito_category, avito_category)
    cat_el = ET.SubElement(kopeika_ad, "Category")
    cat_el.text = kopeika_category

    price_raw = get_text(avito_ad, "Price", "0")
    price_el = ET.SubElement(kopeika_ad, "Price")
    price_el.text = clean_price(price_raw)

    description = get_text(avito_ad, "Description")
    if not description:
        description = title
    desc_el = ET.SubElement(kopeika_ad, "Description")
    desc_el.text = description

    addresses = build_address(avito_ad)
    addresses_el = ET.SubElement(kopeika_ad, "Addresses")
    for addr in addresses:
        addr_el = ET.SubElement(addresses_el, "Address")
        addr_el.text = addr

    avito_images = avito_ad.find("Images")
    if avito_images is not None:
        images_el = ET.SubElement(kopeika_ad, "Images")
        for img in avito_images.findall("Image"):
            url = img.get("url", "")
            if url:
                img_el = ET.SubElement(images_el, "Image")
                img_el.set("url", url)

    return kopeika_ad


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


def convert_file(input_path: str, output_path: str) -> dict:
    """
    Convert an Avito autoload XML file to Kopeika format.
    Returns statistics about the conversion.
    """
    tree = ET.parse(input_path)
    root = tree.getroot()

    kopeika_root = ET.Element("Ads")

    stats = {
        "total": 0,
        "converted": 0,
        "skipped": 0,
        "categories": {},
    }

    ad_elements = root.findall("Ad")
    if not ad_elements:
        ad_elements = root.findall(".//Ad")

    for avito_ad in ad_elements:
        stats["total"] += 1
        try:
            kopeika_ad = convert_ad(avito_ad)
            kopeika_root.append(kopeika_ad)
            stats["converted"] += 1

            cat = get_text(avito_ad, "Category", "Без категории")
            mapped = AVITO_TO_KOPEIKA_CATEGORY.get(cat, cat)
            stats["categories"][f"{cat} -> {mapped}"] = (
                stats["categories"].get(f"{cat} -> {mapped}", 0) + 1
            )
        except Exception as e:
            stats["skipped"] += 1
            ad_id = get_text(avito_ad, "Id", "?")
            print(f"  [!] Ошибка при конвертации объявления Id={ad_id}: {e}", file=sys.stderr)

    xml_output = prettify_xml(kopeika_root)

    with open(output_path, "w", encoding="utf-8") as f:
        f.write(xml_output)

    return stats


def main():
    parser = argparse.ArgumentParser(
        description="Конвертер XML автозагрузки Авито → Копейка (kopeika.shop)"
    )
    parser.add_argument(
        "input_file",
        help="Путь к XML-файлу автозагрузки Авито",
    )
    parser.add_argument(
        "-o", "--output",
        help="Путь к выходному XML-файлу для Копейки (по умолчанию: <input>_kopeika.xml)",
        default=None,
    )
    args = parser.parse_args()

    if not os.path.isfile(args.input_file):
        print(f"Ошибка: файл '{args.input_file}' не найден.", file=sys.stderr)
        sys.exit(1)

    if args.output:
        output_path = args.output
    else:
        base, ext = os.path.splitext(args.input_file)
        output_path = f"{base}_kopeika{ext}"

    print(f"Конвертация: {args.input_file} → {output_path}")
    print()

    stats = convert_file(args.input_file, output_path)

    print(f"Готово!")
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
