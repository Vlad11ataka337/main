# Avito → Копейка: конвертер файла автозагрузки

Этот репозиторий содержит исходный XLSX-файл Avito-автозагрузки и скрипт,
который превращает его в XML для загрузки на [Копейку](https://kopeika.shop/listings/auto-upload).

## Что лежит в репо

- `9459086_2025-12-24T19_40_01Z.xlsx` — исходный файл, выгруженный из Avito
  (3749 объявлений, формат шаблона [Avito Autoload](https://www.avito.ru/autoload/documentation/templates)).
- `convert_avito_to_kopeika.py` — скрипт-конвертер на Python 3.
- `9459086_kopeika.xml` — готовый файл в формате Копейки (результат конвертации).

## Как это работает

Скрипт читает XLSX Avito и для каждого объявления формирует тег `<Ad>` в
XML по [правилам Копейки](https://kopeika.shop/listings/auto-upload):

Обязательные поля на выходе:

- `<Title>` ← `Title`
- `<Category>` ← `GoodsType`/`Category` через справочник `CATEGORY_BY_GOODS_TYPE`
  (его можно подправлять под точные названия категорий на сайте Копейки)
- `<Price>` ← `Price`, приводится к целому числу рублей
- `<Description>` ← `Description`; HTML-теги `<p>`/`<br>` превращаются в переносы строк
- `<Addresses><Address>…</Address></Addresses>` ← `Address` (поддерживает
  несколько адресов через `|`)
- `<Images><Image url="…"/></Images>` ← `ImageUrls` (splitting по `|`, `;`, `,`, `\n`)

Дополнительно переносятся характеристики категорий (`Brand`, `Color`, `Material`,
`Size`, `Gender`, `Condition`, `Mechanism`, `MemorySize`, `IMEI` и т. д.) —
см. `PASSTHROUGH_PARAMS` в скрипте. Служебные поля Avito (`AvitoId`,
`AvitoStatus`, `AvitoDateEnd`, `ListingFee`, `MultiItem`, `MultiName`)
отбрасываются. Телефон нормализуется к формату `+7XXXXXXXXXX`.

Если в строке нет хотя бы одного из обязательных полей, объявление
пропускается и выводится в отчёт (например, строка без `Price`).

## Как запустить

Нужен Python 3.10+ и пакет `openpyxl`:

```bash
pip install openpyxl
python3 convert_avito_to_kopeika.py 9459086_2025-12-24T19_40_01Z.xlsx \
    -o 9459086_kopeika.xml
```

По умолчанию выходной файл кладётся рядом с исходником с суффиксом
`_kopeika.xml`.

## Как загрузить на Копейку

1. Зайти на [kopeika.shop/listings/auto-upload](https://kopeika.shop/listings/auto-upload).
2. Нажать «Загрузить файл» и выбрать `9459086_kopeika.xml`.
3. После проверки объявления появятся в профиле в течение часа.

## Что стоит проверить после конвертации

- **Названия категорий.** Копейка сравнивает `<Category>` строго по названию
  на сайте. Если какая-то категория у вас отличается — поправьте словарь
  `CATEGORY_BY_GOODS_TYPE` в `convert_avito_to_kopeika.py`.
- **Изображения.** Ссылки в Avito ведут на `http://avito.ru/autoload/...`.
  Убедитесь, что они публично доступны (Копейка качает их по URL).
  Если нет — перезалейте картинки на свой хостинг и замените ссылки.
- **Обновление существующих объявлений.** Если вы уже грузили эти товары на
  Копейку и получили `KopeikaId`, добавьте колонку с этим id и занесите
  её в блок генерации (тег `<KopeikaId>`) — тогда объявления будут
  обновляться, а не создаваться заново.
