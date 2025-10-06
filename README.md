# Генерация PDF и PPTX отчётов из CSV/JSON

Скрипт `generate_reports.py` загружает CSV или JSON через pandas, считает метрики, строит график (matplotlib), генерирует PDF (Jinja2 + WeasyPrint) и презентацию PowerPoint (python-pptx).

## Установка зависимостей

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

> Для рендеринга PDF WeasyPrint на Windows требуется установленный стек Cairo/Pango/Harfbuzz. Инструкции см. в документации WeasyPrint (`https://weasyprint.org/`). Для корректной кириллицы установите шрифт DejaVu Sans либо укажите подходящий шрифт в CSS.

## Запуск (CSV)

```powershell
python generate_reports.py --input "отчеты_wildberries_единое_юрлицо.xlsx - Sheet1.csv" --pdf report.pdf --pptx report.pptx --template report_template.html
```

## Запуск (JSON)

Есть пример входного JSON: `sample_input.json` (содержит данные из вашего отчёта). Формат — массив объектов (records).

```powershell
python generate_reports.py --input-json sample_input.json --pdf report.pdf --pptx report.pptx --template report_template.html
```

### Экспорт данных в JSON
Можно сохранить входные данные в JSON (records) для последующего запуска по JSON:

```powershell
python generate_reports.py --input "отчеты_wildberries_единое_юрлицо.xlsx - Sheet1.csv" --export-json data_dump.json
```

Необязательные параметры:
- `--encoding` — кодировка CSV (например, `utf-8`, `cp1251`).
- `--delimiter` — разделитель CSV (если не указан, определяется автоматически).
- `--title` — заголовок отчёта (по умолчанию: "Отчёт по продажам Wildberries").
- `--template` — путь к HTML-шаблону (по умолчанию: `report_template.html`).
- `--input-json` — путь к входному JSON (если указан, имеет приоритет над `--input`).
- `--export-json` — путь для сохранения входных данных в JSON (records).

## Что делает скрипт
- Считывает CSV/JSON в pandas DataFrame.
- Пытается определить колонки суммы, товара и даты (рус/англ эвристики).
- Считает:
  - общее число записей,
  - общую сумму продаж (если колонка найдена),
  - топ‑5 товаров (по сумме или количеству).
- Строит график динамики продаж по дате (или по индексу, если даты нет).
- Генерирует:
  - PDF отчёт: `report.pdf`.
  - Презентацию: `report.pptx`.

## Шаблон HTML
Используется файл `report_template.html` (Jinja2). В шаблон передаются переменные: `title`, `metrics`, `top5_columns`, `top5_rows`, `chart_path`.

## Подсказки
- Если CSV экспортирован из Excel, убедитесь, что он действительно CSV (а не XLSX). Для XLSX сохраните лист как CSV.
- Если автоматически определённые колонки не подходят, можно временно переименовать столбцы в CSV/JSON (например, включить слова: "сумма", "товар", "дата").
- Если график не строится (нет даты/суммы), PDF и PPTX будут без изображения графика.
