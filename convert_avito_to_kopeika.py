#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Конвертер файла автозагрузки Avito (.xlsx) в XML-файл автозагрузки Копейки.

Правила площадок:
  Avito:    https://www.avito.ru/autoload/documentation/templates
  Копейка:  https://kopeika.shop/listings/auto-upload
            https://kopeika.shop/listings/auto-upload/documentation

Структура выходного файла (Копейка):
  <Ads>
    <Ad>
      <Id>…</Id>                    — уникальный id в нашей системе
      <Title>…</Title>              — название
      <Category>…</Category>        — категория (строка, совпадающая с категорией на Копейке)
      <Price>…</Price>              — цена, целое
      <Description>…</Description>  — описание
      <Addresses>
        <Address>…</Address>        — один или несколько адресов
      </Addresses>
      <Images>
        <Image url="…"/>            — одна или несколько фото-ссылок
      </Images>
      …доп. поля категории (Brand, Color, Material, Size, Gender, Condition и т.п.)
    </Ad>
  </Ads>

Скрипт:
    python3 convert_avito_to_kopeika.py <input.xlsx> [-o output.xml]
"""

from __future__ import annotations

import argparse
import html
import os
import re
import sys
from typing import Any, Iterable
from xml.sax.saxutils import escape as xml_escape

import openpyxl


# ---------------------------------------------------------------------------
# Справочник сопоставлений Avito -> Копейка
# ---------------------------------------------------------------------------

# Высокоуровневая категория Avito (столбец Category) -> категория на Копейке.
# Копейка принимает произвольную строку, но она должна совпадать с категорией
# на сайте. Здесь мы приводим её к человеко-читаемому виду из Avito и
# дополнительно уточняем через GoodsType, если он понятнее.
CATEGORY_BY_GOODS_TYPE: dict[str, str] = {
    "Мужская одежда": "Мужская одежда",
    "Женская одежда": "Женская одежда",
    "Мужская обувь": "Мужская обувь",
    "Женская обувь": "Женская обувь",
    "Детская одежда и обувь": "Детская одежда и обувь",
    "Сумки, рюкзаки и чемоданы": "Сумки и рюкзаки",
    "Аксессуары": "Аксессуары",
    "Ювелирные изделия": "Украшения",
    "Часы": "Часы",
    "Игрушки": "Игрушки",
    "Настольные игры": "Настольные игры",
    "Головные уборы": "Головные уборы",
}

# Поля-«параметры», которые мы перекладываем 1:1 (если они заполнены).
# Ключ — столбец в Avito, значение — тег в Копейке.
PASSTHROUGH_PARAMS: dict[str, str] = {
    "Brand": "Brand",
    "Model": "Model",
    "Color": "Color",
    "ColorName": "ColorName",
    "Material": "Material",
    "MaterialsOdezhda": "Material",   # у одежды Avito использует отдельное поле
    "Size": "Size",
    "Gender": "Gender",
    "Condition": "Condition",
    "TargetAudience": "TargetAudience",
    "CompanyName": "CompanyName",
    "ManagerName": "ContactName",
    "ContactPhone": "Phone",
    "EMail": "Email",
    "ContactMethod": "ContactMethod",
    "Mechanism": "Mechanism",
    "StrapType": "StrapType",
    "CaseCondition": "CaseCondition",
    "InsertStone": "InsertStone",
    "NumberStone": "NumberStone",
    "Proba": "Proba",
    "MemorySize": "MemorySize",
    "RamSize": "RamSize",
    "SimConfig": "SimConfig",
    "ScreenCondition": "ScreenCondition",
    "IMEI": "IMEI",
    "Functions": "Functions",
    "Character": "Character",
    "Thematics": "Thematics",
    "SeriesLEGO": "Series",
    "Set": "Set",
    "Apparel": "Apparel",
    "ApparelType": "ApparelType",
    "SleeveType": "SleeveType",
    "TopType": "TopType",
    "SuitStyle": "SuitStyle",
    "PantsStyle": "PantsStyle",
    "WomenPantsModel": "WomenPantsModel",
    "Toys": "Toys",
    "TypeOfToy": "TypeOfToy",
    "ProductType": "ProductType",
    "ProductSubType": "ProductSubType",
    "GoodsSubType": "Subcategory",
    "Vendor": "Vendor",
    "AdType": "AdType",
}

# Поля Avito, которые в выходной файл не идут (служебные).
SKIP_FIELDS: set[str] = {
    "AvitoId",
    "AvitoStatus",
    "AvitoDateEnd",
    "ListingFee",
    "Category",          # берём через маппинг
    "GoodsType",         # используем для выбора категории
    "Title",
    "Description",
    "Price",
    "ImageUrls",
    "Address",
    "Id",
    "MultiItem",
    "MultiName",
}


# ---------------------------------------------------------------------------
# Утилиты
# ---------------------------------------------------------------------------

_HTML_BR = re.compile(r"<\s*br\s*/?\s*>", re.IGNORECASE)
_HTML_P_OPEN = re.compile(r"<\s*p[^>]*>", re.IGNORECASE)
_HTML_P_CLOSE = re.compile(r"<\s*/\s*p\s*>", re.IGNORECASE)
_HTML_TAG = re.compile(r"<[^>]+>")
_MULTI_NL = re.compile(r"\n{3,}")


def clean_description(text: str | None) -> str:
    """Avito позволяет небольшой набор HTML-тегов в описании.
    Копейка принимает обычный текст. Превращаем разметку в переносы строк."""
    if text is None:
        return ""
    s = str(text)
    s = html.unescape(s)
    s = _HTML_BR.sub("\n", s)
    s = _HTML_P_CLOSE.sub("\n", s)
    s = _HTML_P_OPEN.sub("", s)
    s = _HTML_TAG.sub("", s)
    s = s.replace("\r", "\n")
    s = _MULTI_NL.sub("\n\n", s)
    return s.strip()


def split_images(raw: Any) -> list[str]:
    """В Avito картинки лежат одной строкой, разделённые '|' (или '\\n')."""
    if raw is None:
        return []
    s = str(raw)
    parts = re.split(r"\s*[|\n;,]\s*", s)
    return [p.strip() for p in parts if p and p.strip().startswith(("http://", "https://"))]


def split_addresses(raw: Any) -> list[str]:
    """Адреса в Avito — одна строка; у нас бывает, что через '|' их несколько."""
    if raw is None:
        return []
    s = str(raw).strip()
    if not s:
        return []
    parts = [p.strip() for p in re.split(r"\s*\|\s*", s) if p.strip()]
    return parts or [s]


def norm_phone(raw: Any) -> str:
    """Нормализуем телефон к виду +7XXXXXXXXXX, если это похоже на РФ-номер."""
    if raw is None:
        return ""
    digits = re.sub(r"\D+", "", str(raw))
    if not digits:
        return ""
    if len(digits) == 11 and digits.startswith(("7", "8")):
        return "+7" + digits[1:]
    if len(digits) == 10:
        return "+7" + digits
    return "+" + digits


def norm_price(raw: Any) -> str:
    """Цена — целое число в рублях."""
    if raw is None or raw == "":
        return ""
    try:
        return str(int(float(str(raw).replace(",", ".").replace(" ", ""))))
    except (TypeError, ValueError):
        return ""


def pick_category(row: dict[str, Any]) -> str:
    """Подбираем категорию Копейки по данным Avito."""
    goods = (row.get("GoodsType") or "").strip()
    if goods and goods in CATEGORY_BY_GOODS_TYPE:
        return CATEGORY_BY_GOODS_TYPE[goods]
    cat = (row.get("Category") or "").strip()
    return cat or goods or "Прочее"


# ---------------------------------------------------------------------------
# Генерация XML
# ---------------------------------------------------------------------------


def xml_tag(name: str, value: str, indent: str = "    ") -> str:
    return f"{indent}<{name}>{xml_escape(value)}</{name}>\n"


REQUIRED_FIELDS = ("Title", "Category", "Price", "Description", "Images", "Address")


def build_ad_xml(row: dict[str, Any]) -> tuple[str | None, list[str]]:
    """Формирует XML одного объявления.

    Возвращает (xml_text | None, missing_fields)."""
    title = (row.get("Title") or "").strip()
    description = clean_description(row.get("Description"))
    price = norm_price(row.get("Price"))
    images = split_images(row.get("ImageUrls"))
    addresses = split_addresses(row.get("Address"))
    category = pick_category(row)
    ad_id = row.get("Id")

    missing: list[str] = []
    if not title: missing.append("Title")
    if not category: missing.append("Category")
    if not price: missing.append("Price")
    if not description: missing.append("Description")
    if not images: missing.append("Images")
    if not addresses: missing.append("Address")
    if missing:
        return None, missing

    out: list[str] = ["  <Ad>\n"]
    if ad_id not in (None, ""):
        out.append(xml_tag("Id", str(ad_id)))
    out.append(xml_tag("Title", title))
    out.append(xml_tag("Category", category))
    out.append(xml_tag("Price", price))
    out.append(xml_tag("Description", description))

    out.append("    <Addresses>\n")
    for addr in addresses:
        out.append(xml_tag("Address", addr, indent="      "))
    out.append("    </Addresses>\n")

    out.append("    <Images>\n")
    for url in images:
        out.append(f'      <Image url="{xml_escape(url, {chr(34): "&quot;"})}"/>\n')
    out.append("    </Images>\n")

    for src_key, dst_tag in PASSTHROUGH_PARAMS.items():
        value = row.get(src_key)
        if value is None or str(value).strip() == "":
            continue
        text = str(value).strip()
        if src_key == "ContactPhone":
            text = norm_phone(value) or text
        out.append(xml_tag(dst_tag, text))

    out.append("  </Ad>\n")
    return "".join(out), []


def iter_rows(xlsx_path: str) -> Iterable[dict[str, Any]]:
    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    rows = ws.iter_rows(values_only=True)
    headers = [str(h).strip() if h is not None else "" for h in next(rows)]
    for r in rows:
        if r is None:
            continue
        if all(v is None or str(v).strip() == "" for v in r):
            continue
        yield dict(zip(headers, r))


def convert(xlsx_path: str, out_path: str) -> tuple[int, int, list[tuple[Any, list[str]]]]:
    total = 0
    written = 0
    skipped: list[tuple[Any, list[str]]] = []
    with open(out_path, "w", encoding="utf-8") as f:
        f.write('<?xml version="1.0" encoding="UTF-8"?>\n')
        f.write("<Ads>\n")
        for row in iter_rows(xlsx_path):
            total += 1
            chunk, missing = build_ad_xml(row)
            if chunk is None:
                skipped.append((row.get("Id"), missing))
                continue
            f.write(chunk)
            written += 1
        f.write("</Ads>\n")
    return total, written, skipped


# ---------------------------------------------------------------------------
# Точка входа
# ---------------------------------------------------------------------------


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Конвертирует файл автозагрузки Avito (.xlsx) в XML для Копейки.",
    )
    parser.add_argument("input", help="Путь к .xlsx файлу Avito")
    parser.add_argument(
        "-o",
        "--output",
        default=None,
        help="Путь к выходному XML. По умолчанию — рядом с исходником, с суффиксом _kopeika.xml",
    )
    args = parser.parse_args(argv)

    in_path = args.input
    if not os.path.isfile(in_path):
        print(f"Файл не найден: {in_path}", file=sys.stderr)
        return 2

    out_path = args.output or (os.path.splitext(in_path)[0] + "_kopeika.xml")
    total, written, skipped = convert(in_path, out_path)
    print(f"Готово: {written} из {total} объявлений записано в {out_path}")
    if skipped:
        print(
            f"Пропущено {len(skipped)} строк без обязательных полей "
            "(Title/Category/Price/Description/Images/Address):"
        )
        for ad_id, miss in skipped[:20]:
            print(f"  Id={ad_id}: нет {', '.join(miss)}")
        if len(skipped) > 20:
            print(f"  …и ещё {len(skipped) - 20}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
