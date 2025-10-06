#!/usr/bin/env python3
"""
Генератор PDF-отчёта и PowerPoint-презентации на основе входного CSV.

Зависимости:
- pandas
- jinja2
- weasyprint
- python-pptx
- matplotlib

Пример запуска:
python generate_reports.py --input "отчеты_wildberries_единое_юрлицо.xlsx - Sheet1.csv" --pdf report.pdf --pptx report.pptx
"""

import argparse
import os
import sys
import tempfile
from datetime import datetime
from typing import Optional, Tuple, Dict, Any
from typing import List

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import base64

from jinja2 import Environment, BaseLoader, select_autoescape
from weasyprint import HTML, CSS
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN


def parse_args() -> argparse.Namespace:
	parser = argparse.ArgumentParser(
		description="Сгенерировать PDF-отчёт и PowerPoint-презентацию из CSV или JSON."
	)
	parser.add_argument(
		"--input",
		default=None,
		help="Путь к входному CSV-файлу.",
	)
	parser.add_argument(
		"--pdf",
		default="report.pdf",
		help="Путь для сохранения PDF-отчёта (по умолчанию: report.pdf).",
	)
	parser.add_argument(
		"--pptx",
		default="report.pptx",
		help="Путь для сохранения презентации PPTX (по умолчанию: report.pptx).",
	)
	parser.add_argument(
		"--encoding",
		default=None,
		help="Кодировка CSV (если не указана, pandas попытается определить автоматически).",
	)
	parser.add_argument(
		"--delimiter",
		default=None,
		help="Разделитель CSV (если не указан, pandas попытается определить автоматически).",
	)
	parser.add_argument(
		"--title",
		default="Отчёт по продажам Wildberries",
		help="Заголовок отчёта.",
	)
	parser.add_argument(
		"--template",
		default="report_template.html",
		help="Путь к HTML-шаблону для PDF (Jinja2).",
	)
	parser.add_argument(
		"--input-json",
		help="Путь к входному JSON (альтернатива CSV). Если указан, приоритетнее, чем --input.",
	)
	parser.add_argument(
		"--export-json",
		help="Путь для сохранения данных отчёта в JSON (records). Опционально.",
	)
	return parser.parse_args()


def load_csv(input_path: str, encoding: Optional[str], delimiter: Optional[str]) -> pd.DataFrame:
	if not os.path.isfile(input_path):
		raise FileNotFoundError(f"Файл не найден: {input_path}")

	# pandas умеет авто-определять разделитель при sep=None и engine='python'
	sep = delimiter if delimiter else None
	df = pd.read_csv(
		input_path,
		sep=sep,
		engine="python" if sep is None else "c",
		encoding=encoding,
	)
	return df


def load_json(input_json_path: str) -> pd.DataFrame:
	if not os.path.isfile(input_json_path):
		raise FileNotFoundError(f"Файл не найден: {input_json_path}")
	# Ожидаем формат: список объектов (records)
	return pd.read_json(input_json_path, orient="records", dtype=False)


def detect_columns(df: pd.DataFrame) -> Tuple[Optional[str], Optional[str], Optional[str]]:
	"""
	Эвристики для определения:
	- sum_col: колонка суммы/выручки
	- item_col: колонка товара/наименования/SKU
	- date_col: колонка даты
	"""
	cols_lower = {c: str(c).strip().lower() for c in df.columns}

	# Кандидаты по частям имени
	sum_keys = ["sum", "amount", "итог", "сумм", "выруч", "total", "price", "стоим", "доход"]
	item_keys = ["товар", "наимен", "sku", "артикул", "product", "item", "назв"]
	date_keys = ["date", "дата", "dat"]

	def pick_first(keys):
		for col, low in cols_lower.items():
			if any(k in low for k in keys):
				return col
		return None

	sum_col = pick_first(sum_keys)
	item_col = pick_first(item_keys)
	date_col = pick_first(date_keys)

	return sum_col, item_col, date_col


def coerce_numeric_series(series: pd.Series) -> pd.Series:
	return pd.to_numeric(series, errors="coerce").fillna(0.0)


def coerce_datetime_series(series: pd.Series) -> pd.Series:
	return pd.to_datetime(series, errors="coerce")


def compute_metrics(
	df: pd.DataFrame, sum_col: Optional[str], item_col: Optional[str]
) -> Tuple[int, float, pd.DataFrame]:
	"""
	Возвращает:
	- total_rows: количество записей
	- total_sales: сумма продаж (0, если нет числовой колонки с суммой)
	- top_df: топ-10 позиций по объёму продаж (если нет суммы — по количеству)
	"""
	total_rows = int(len(df))

	total_sales = 0.0
	df_for_top = df.copy()

	if sum_col and sum_col in df.columns:
		df_for_top[sum_col] = coerce_numeric_series(df_for_top[sum_col])
		total_sales = float(df_for_top[sum_col].sum())
	else:
		sum_col = None  # для логики ниже

	# Топ-10
	if item_col and item_col in df_for_top.columns:
		if sum_col:
			top5_df = (
				df_for_top.groupby(item_col, dropna=False)[sum_col]
				.sum()
				.sort_values(ascending=False)
				.head(10)
				.reset_index()
			)
			top5_df.columns = [item_col, "Сумма продаж"]
		else:
			top5_df = (
				df_for_top.groupby(item_col, dropna=False)
				.size()
				.sort_values(ascending=False)
				.head(10)
				.reset_index(name="Количество")
			)
	else:
		# Нет колонки товара — покажем топ-10 по сумме или по количеству строк
		if sum_col:
			# Возьмём любые 10 строк с наибольшей суммой как "позиции"
			temp = df_for_top.copy()
			temp["__row__"] = np.arange(len(temp))
			temp = temp.sort_values(by=sum_col, ascending=False).head(10)
			top5_df = temp[[sum_col]].reset_index(drop=True)
			top5_df.rename(columns={sum_col: "Сумма продаж"}, inplace=True)
		else:
			# Просто 10 любых строк
			top5_df = df_for_top.head(10).reset_index(drop=True)

	return total_rows, total_sales, top5_df


def create_sales_chart(
	df: pd.DataFrame,
	date_col: Optional[str],
	sum_col: Optional[str],
	output_path: str,
	title: str = "Динамика продаж по дате",
) -> bool:
	"""
	Строит и сохраняет график. Возвращает True, если построен и сохранён, иначе False.
	"""
	if date_col and date_col in df.columns:
		dates = coerce_datetime_series(df[date_col])
		valid = dates.notna()
		if valid.sum() == 0:
			return False

		if sum_col and sum_col in df.columns:
			amounts = coerce_numeric_series(df[sum_col])
			work = pd.DataFrame({ "date": dates, "amount": amounts })[valid]
			daily = work.groupby(work["date"].dt.date)["amount"].sum().sort_index()
		else:
			# Нет суммы — посчитаем количество записей по дням
			work = pd.DataFrame({ "date": dates })[valid]
			daily = work.groupby(work["date"].dt.date).size()
	else:
		# Нет даты — построим псевдографик по индексу
		if sum_col and sum_col in df.columns:
			series = coerce_numeric_series(df[sum_col])
			daily = pd.Series(series.values, index=np.arange(len(series)))
			title = "Продажи по индексу записи"
		else:
			return False

	plt.figure(figsize=(8, 4.5), dpi=150)
	daily.plot(kind="line", marker="o")
	plt.title(title)
	plt.xlabel("Дата" if date_col else "Индекс")
	plt.ylabel("Сумма продаж" if sum_col else "Количество")
	plt.grid(True, alpha=0.3)
	plt.tight_layout()
	plt.savefig(output_path, bbox_inches="tight")
	plt.close()
	return True


def create_all_charts(
	df: pd.DataFrame,
	date_col: Optional[str],
	sum_col: Optional[str],
	item_col: Optional[str],
	output_dir: str,
) -> List[str]:
	"""
	Создаёт до 6 графиков и возвращает список путей к изображениям (PNG).
	Пытается использовать дату/сумму/товар, при отсутствии — делает разумные фолбэки по индексу/количеству.
	"""
	chart_paths: List[str] = []
	stamp = datetime.now().strftime('%Y%m%d_%H%M%S')

	def _safe_plot(save_path: str, plot_fn) -> None:
		try:
			plot_fn()
			plt.tight_layout()
			plt.savefig(save_path, bbox_inches="tight", dpi=150)
			plt.close()
			chart_paths.append(save_path)
		except Exception:
			plt.close()
			pass

	# 1) Динамика продаж по дате (или по индексу)
	path1 = os.path.join(output_dir, f"chart1_daily_sum_{stamp}.png")
	def plot1():
		plt.figure(figsize=(8, 4.5))
		if date_col and date_col in df.columns and sum_col and sum_col in df.columns:
			dates = coerce_datetime_series(df[date_col])
			amts = coerce_numeric_series(df[sum_col])
			work = pd.DataFrame({"date": dates, "amount": amts})
			work = work[work["date"].notna()]
			daily = work.groupby(work["date"].dt.date)["amount"].sum().sort_index()
			plt.plot(daily.index, daily.values, marker="o")
			plt.xlabel("Дата")
			plt.ylabel("Сумма продаж")
			plt.title("Динамика продаж по дате")
		else:
			series = coerce_numeric_series(df[sum_col]) if (sum_col and sum_col in df.columns) else pd.Series(np.ones(len(df)))
			plt.plot(np.arange(len(series)), series.values, marker="o")
			plt.xlabel("Индекс")
			plt.ylabel("Сумма продаж" if (sum_col and sum_col in df.columns) else "Количество")
			plt.title("Продажи по индексу")
		plt.grid(True, alpha=0.3)
	_safe_plot(path1, plot1)

	# 2) Количество записей по дате (или индекс)
	path2 = os.path.join(output_dir, f"chart2_daily_count_{stamp}.png")
	def plot2():
		plt.figure(figsize=(8, 4.5))
		if date_col and date_col in df.columns:
			dates = coerce_datetime_series(df[date_col])
			valid = dates.notna()
			if valid.any():
				counts = pd.Series(1, index=dates[valid]).groupby(dates[valid].dt.date).sum().sort_index()
				plt.plot(counts.index, counts.values, marker="o")
				plt.xlabel("Дата")
				plt.ylabel("Количество записей")
				plt.title("Количество записей по дате")
			else:
				raise ValueError("no valid dates")
		else:
			plt.plot(np.arange(len(df)), np.ones(len(df)), marker="o")
			plt.xlabel("Индекс")
			plt.ylabel("Количество")
			plt.title("Количество по индексу")
		plt.grid(True, alpha=0.3)
	_safe_plot(path2, plot2)

	# 3) Месячная сумма продаж (или по неделям при отсутствии месяцев)
	path3 = os.path.join(output_dir, f"chart3_monthly_sum_{stamp}.png")
	def plot3():
		plt.figure(figsize=(8, 4.5))
		if date_col and date_col in df.columns and sum_col and sum_col in df.columns:
			dates = coerce_datetime_series(df[date_col])
			amts = coerce_numeric_series(df[sum_col])
			work = pd.DataFrame({"date": dates, "amount": amts})
			work = work[work["date"].notna()]
			if work.empty:
				raise ValueError("no valid dates")
			monthly = work.groupby([work["date"].dt.to_period("M").dt.to_timestamp()])["amount"].sum().sort_index()
			plt.bar(monthly.index.astype(str), monthly.values)
			plt.xticks(rotation=45, ha='right')
			plt.xlabel("Месяц")
			plt.ylabel("Сумма продаж")
			plt.title("Сумма продаж по месяцам")
		else:
			raise ValueError("no date or sum")
	_safe_plot(path3, plot3)

	# 4) Накопленные продажи (cumulative)
	path4 = os.path.join(output_dir, f"chart4_cumulative_sum_{stamp}.png")
	def plot4():
		plt.figure(figsize=(8, 4.5))
		if date_col and date_col in df.columns and sum_col and sum_col in df.columns:
			dates = coerce_datetime_series(df[date_col])
			amts = coerce_numeric_series(df[sum_col])
			work = pd.DataFrame({"date": dates, "amount": amts})
			work = work[work["date"].notna()].sort_values("date")
			if work.empty:
				raise ValueError("no valid dates")
			cs = work.set_index("date")["amount"].cumsum()
			plt.plot(cs.index, cs.values)
			plt.xlabel("Дата")
			plt.ylabel("Накопленная сумма")
			plt.title("Накопленные продажи")
			plt.grid(True, alpha=0.3)
		else:
			raise ValueError("no date or sum")
	_safe_plot(path4, plot4)

	# 5) Гистограмма сумм продаж (или иной метрики)
	path5 = os.path.join(output_dir, f"chart5_hist_amount_{stamp}.png")
	def plot5():
		plt.figure(figsize=(8, 4.5))
		series = None
		if sum_col and sum_col in df.columns:
			series = coerce_numeric_series(df[sum_col])
			plt.hist(series.values, bins=20, alpha=0.8)
			plt.xlabel("Сумма продаж")
			plt.title("Распределение сумм продаж")
		else:
			raise ValueError("no sum column")
	_safe_plot(path5, plot5)

	# 6) Топ-N товаров (по сумме или количеству)
	path6 = os.path.join(output_dir, f"chart6_top_items_{stamp}.png")
	def plot6():
		plt.figure(figsize=(8, 4.5))
		if item_col and item_col in df.columns:
			if sum_col and sum_col in df.columns:
				amts = coerce_numeric_series(df[sum_col])
				work = pd.DataFrame({"item": df[item_col], "amount": amts})
				top = work.groupby("item")["amount"].sum().sort_values(ascending=False).head(10)
				plt.bar(top.index.astype(str), top.values)
				plt.ylabel("Сумма продаж")
				plt.title("Топ-10 товаров по сумме")
			else:
				top = df.groupby(item_col).size().sort_values(ascending=False).head(10)
				plt.bar(top.index.astype(str), top.values)
				plt.ylabel("Количество")
				plt.title("Топ-10 товаров по количеству")
			plt.xticks(rotation=45, ha='right')
			plt.xlabel("Товар")
		else:
			raise ValueError("no item column")
	_safe_plot(path6, plot6)

	return chart_paths


def _coerce_numeric_with_commas(series: pd.Series) -> pd.Series:
	# Преобразует строки с запятой как десятичным разделителем
	work = series.astype(str).str.replace(" ", "", regex=False).str.replace(",", ".", regex=False)
	return pd.to_numeric(work, errors="coerce").fillna(0.0)

def create_report_number_sale_chart(
	df: pd.DataFrame,
	output_dir: str,
	report_no_candidates: Optional[List[str]] = None,
	sale_candidates: Optional[List[str]] = None,
) -> Optional[str]:
	"""
	Строит график: Номер отчёта (целое, ось X) — Продажа (нецелое, ось Y).
	Возвращает путь к PNG или None.
	"""
	report_no_candidates = report_no_candidates or [
		"№ отчета", "№ отчёта", "номер", "№", "report", "id"
	]
	sale_candidates = sale_candidates or [
		"продажа", "sale", "amount", "sum", "выруч", "total"
	]

	def find_col(cands: List[str]) -> Optional[str]:
		cols_lower = {c: str(c).strip().lower() for c in df.columns}
		for col, low in cols_lower.items():
			if any(k in low for k in cands):
				return col
		return None

	report_col = find_col(report_no_candidates)
	sale_col = find_col(sale_candidates)
	if not report_col or not sale_col:
		return None

	report_series = pd.to_numeric(df[report_col], errors="coerce").fillna(0).astype(int)
	sale_series = _coerce_numeric_with_commas(df[sale_col])

	if len(report_series) == 0 or len(sale_series) == 0:
		return None

	stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
	path = os.path.join(output_dir, f"chart_report_vs_sale_{stamp}.png")
	plt.figure(figsize=(8, 4.5))
	plt.plot(report_series.values, sale_series.values, marker="o")
	plt.xlabel("Номер отчёта")
	plt.ylabel("Продажа")
	plt.title("Номер отчёта vs Продажа")
	plt.grid(True, alpha=0.3)
	plt.tight_layout()
	plt.savefig(path, bbox_inches="tight", dpi=150)
	plt.close()
	return path


def render_pdf_html(
	title: str,
	metrics: Dict[str, Any],
	top5_df: pd.DataFrame,
	chart_path: Optional[str],
	chart_paths: Optional[List[str]],
	template_path: str,
) -> str:
	"""
	Возвращает HTML-строку для PDF на основе внешнего шаблона.
	"""
	if not os.path.isfile(template_path):
		raise FileNotFoundError(f"HTML-шаблон не найден: {template_path}")
	with open(template_path, "r", encoding="utf-8") as f:
		template_str = f.read()

	env = Environment(loader=BaseLoader(), autoescape=select_autoescape(["html", "xml"]))
	template = env.from_string(template_str)

	# Подготовим данные для таблицы
	top5_columns = [str(c) for c in top5_df.columns]
	top5_rows = [[("" if pd.isna(v) else v) for v in row] for row in top5_df.values.tolist()]

	html = template.render(
		title=title,
		metrics=metrics,
		top5_columns=top5_columns,
		top5_rows=top5_rows,
		chart_path=chart_path,
		charts=(chart_paths or []),
	)
	return html


def _img_path_to_data_uri(img_path: Optional[str]) -> Optional[str]:
	if not img_path or not os.path.isfile(img_path):
		return None
	try:
		with open(img_path, "rb") as f:
			b64 = base64.b64encode(f.read()).decode("ascii")
		return f"data:image/png;base64,{b64}"
	except Exception:
		return None


def generate_pdf(
	df: pd.DataFrame,
	title: str,
	total_rows: int,
	total_sales: float,
	top5_df: pd.DataFrame,
	chart_path: Optional[str],
	chart_paths: Optional[List[str]],
	output_pdf: str,
	template_path: str,
) -> None:
	"""
	Генерация PDF через HTML (Jinja2) + WeasyPrint.
	"""
	metrics = {
		"total_rows": total_rows,
		"total_sales": total_sales,
		"report_date": datetime.now().strftime("%Y-%m-%d %H:%M"),
	}

	# Преобразуем пути к изображениям в data URI, чтобы WeasyPrint корректно встраивал их даже из temp-папки
	chart_data_uri = _img_path_to_data_uri(chart_path)
	charts_data_uris: List[str] = []
	for p in (chart_paths or []):
		uri = _img_path_to_data_uri(p)
		if uri:
			charts_data_uris.append(uri)

	html = render_pdf_html(title, metrics, top5_df, chart_data_uri, charts_data_uris, template_path)

	css = CSS(string="""
      @page { size: A4; margin: 18mm; }
      img { image-rendering: -webkit-optimize-contrast; }
    """)

	base_dir = os.getcwd()
	HTML(string=html, base_url=base_dir).write_pdf(output_pdf, stylesheets=[css])


def generate_pptx(
	title: str,
	total_rows: int,
	total_sales: float,
	top5_df: pd.DataFrame,
	chart_path: Optional[str],
	chart_paths: Optional[List[str]],
	output_pptx: str,
) -> None:
	"""
	Генерация презентации PowerPoint (python-pptx).
	"""
	prs = Presentation()

	# 1) Титульный слайд
	title_slide_layout = prs.slide_layouts[0]  # Title
	slide1 = prs.slides.add_slide(title_slide_layout)
	slide1.shapes.title.text = title
	subtitle = slide1.placeholders[1]
	subtitle.text = f"Дата формирования: {datetime.now().strftime('%Y-%m-%d %H:%M')}"

	# 2) Сводные метрики
	title_and_content_layout = prs.slide_layouts[1]  # Title and Content
	slide2 = prs.slides.add_slide(title_and_content_layout)
	slide2.shapes.title.text = "Сводные показатели"
	tf = slide2.shapes.placeholders[1].text_frame
	tf.clear()
	p = tf.paragraphs[0]
	p.text = f"Количество записей: {total_rows}"
	p.font.size = Pt(18)

	p2 = tf.add_paragraph()
	# Форматируем сумму: без .00 если целая
	if abs(total_sales - round(total_sales)) < 1e-9:
		total_sales_str = f"{int(round(total_sales)):,}".replace(",", " ")
	else:
		total_sales_str = f"{total_sales:,.2f}".replace(",", " ")
	p2.text = f"Сумма продаж: {total_sales_str}"
	p2.level = 0
	p2.font.size = Pt(18)

	# 3) Таблица Топ-10
	slide3 = prs.slides.add_slide(title_and_content_layout)
	slide3.shapes.title.text = "Топ-10 товаров"

	rows, cols = top5_df.shape
	# Добавим строку заголовков
	rows += 1
	left = Inches(0.5)
	top = Inches(1.5)
	width = Inches(9.0)
	height = Inches(0.8 + 0.3 * rows)

	table = slide3.shapes.add_table(rows, cols, left, top, width, height).table

	# Заголовки
	for j, col_name in enumerate(top5_df.columns):
		table.cell(0, j).text = str(col_name)

	# Данные
	for i in range(top5_df.shape[0]):
		for j in range(cols):
			val = top5_df.iat[i, j]
			table.cell(i + 1, j).text = "" if pd.isna(val) else str(val)

	# 4) Слайд с основным графиком (если есть)
	if chart_path and os.path.isfile(chart_path):
		slide4 = prs.slides.add_slide(title_and_content_layout)
		slide4.shapes.title.text = "График динамики продаж"
		pic_left = Inches(1)
		pic_top = Inches(1.5)
		pic_width = Inches(8)
		slide4.shapes.add_picture(chart_path, pic_left, pic_top, width=pic_width)

	# 5) Слайды для дополнительных графиков
	if chart_paths:
		for idx, cp in enumerate(chart_paths, start=1):
			if not cp or not os.path.isfile(cp):
				continue
			s = prs.slides.add_slide(title_and_content_layout)
			# Последний график — номер отчёта vs продажа
			if idx == len(chart_paths):
				s.shapes.title.text = "Номер отчёта vs Продажа"
			else:
				s.shapes.title.text = f"График {idx}"
			pic_left = Inches(1)
			pic_top = Inches(1.5)
			pic_width = Inches(8)
			s.shapes.add_picture(cp, pic_left, pic_top, width=pic_width)

	prs.save(output_pptx)


def main():
	args = parse_args()

	# Валидация входа: нужен либо CSV (--input), либо JSON (--input-json)
	if not args.input and not args.input_json:
		print("Ошибка: укажите хотя бы один источник данных: --input (CSV) или --input-json (JSON)", file=sys.stderr)
		sys.exit(2)

	# Загрузка данных: JSON имеет приоритет, если указан
	if args.input_json:
		df = load_json(args.input_json)
	else:
		df = load_csv(args.input, args.encoding, args.delimiter)

	sum_col, item_col, date_col = detect_columns(df)

	# Приведём данные, если распознаны колонки
	if sum_col and sum_col in df.columns:
		df[sum_col] = coerce_numeric_series(df[sum_col])
	if date_col and date_col in df.columns:
		df[date_col] = coerce_datetime_series(df[date_col])

	# Экспорт JSON по запросу (до агрегаций структура не меняется)
	if args.export_json:
		try:
			# Сохраним исходные данные в JSON (records)
			df.to_json(args.export_json, orient="records", force_ascii=False, date_format="iso")
		except Exception as e:
			print(f"Не удалось сохранить JSON: {e}", file=sys.stderr)

	total_rows, total_sales, top5_df = compute_metrics(df, sum_col, item_col)

	# Построение графика
	tmp_dir = tempfile.gettempdir()
	chart_path = os.path.join(tmp_dir, f"sales_chart_{datetime.now().strftime('%Y%m%d_%H%M%S')}.png")
	chart_built = create_sales_chart(df, date_col, sum_col, chart_path)
	if not chart_built:
		chart_path = None
	# Дополнительно: 6 графиков
	chart_paths = create_all_charts(df, date_col, sum_col, item_col, tmp_dir)
	# Добавим в конец специальный график: Номер отчёта vs Продажа
	report_vs_sale = create_report_number_sale_chart(df, tmp_dir)
	if report_vs_sale:
		chart_paths.append(report_vs_sale)

	# Генерация PDF
	generate_pdf(
		df=df,
		title=args.title,
		total_rows=total_rows,
		total_sales=total_sales,
		top5_df=top5_df,
		chart_path=chart_path,
		chart_paths=chart_paths,
		output_pdf=args.pdf,
		template_path=args.template,
	)

	# Генерация PPTX
	generate_pptx(
		title=args.title,
		total_rows=total_rows,
		total_sales=total_sales,
		top5_df=top5_df,
		chart_path=chart_path,
		chart_paths=chart_paths,
		output_pptx=args.pptx,
	)

	print(f"PDF сохранён: {os.path.abspath(args.pdf)}")
	print(f"PPTX сохранён: {os.path.abspath(args.pptx)}")
	if args.export_json:
		print(f"JSON сохранён: {os.path.abspath(args.export_json)}")
	if chart_path:
		print(f"Временной график: {chart_path}")
	if chart_paths:
		print(f"Доп. графики (кол-во): {len(chart_paths)}")


if __name__ == "__main__":
	# Для рендеринга кириллицы в PDF желательно наличие шрифта DejaVu Sans в системе.
	# WeasyPrint на Windows требует установку зависимостей Cairo/Pango/Harfbuzz.
	try:
		main()
	except Exception as e:
		print(f"Ошибка: {e}", file=sys.stderr)
		sys.exit(1)
