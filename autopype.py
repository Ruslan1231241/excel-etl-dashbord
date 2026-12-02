import os
import glob
import sqlite3
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, PieChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.layout import Layout, ManualLayout

# 0. ПОДГОТОВКА ПУТЕЙ И ПАПОК (жесткая привязка к папке со скриптом)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
INPUT_DIR = os.path.join(BASE_DIR, "input")
OUTPUT_DIR = os.path.join(BASE_DIR, "output")
DB_PATH = os.path.join(BASE_DIR, "sales_analytics.db")

os.makedirs(INPUT_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

# 1. EXTRACT: Сбор всех Excel-файлов из папки input
files = glob.glob(os.path.join(INPUT_DIR, "*.xlsx"))
if not files:
    print("Ошибка: Положите хотя бы один .xlsx файл в папку 'input'!")
    exit()

df_list = [pd.read_excel(f) for f in files]
raw_data = pd.concat(df_list, ignore_index=True)

# 2. TRANSFORM: Очистка, фильтрация и обогащение данных
clean_data = (
    raw_data
    .drop_duplicates()
    .dropna(subset=["Дата", "Сумма", "Категория"])
    .copy()
)
clean_data = clean_data[clean_data["Сумма"] > 0]
clean_data["Дата"] = pd.to_datetime(clean_data["Дата"])
clean_data["Месяц"] = clean_data["Дата"].dt.to_period("M").astype(str)

# 3. LOAD & SQL: Загрузка в БД и сборка 2 аналитических витрин (с оконными функциями)
conn = sqlite3.connect(DB_PATH)
clean_data.to_sql("sales", conn, if_exists="replace", index=False)

# Витрина 1: Аналитика по категориям + доля в общей выручке (оконная функция OVER)
query_categories = """
SELECT 
    Категория,
    COUNT(*) AS Заказов,
    ROUND(SUM(Сумма), 2) AS Выручка,
    ROUND(AVG(Сумма), 2) AS Средний_чек,
    ROUND(SUM(Сумма) * 100.0 / SUM(SUM(Сумма)) OVER (), 1) AS Доля_выручки_проц
FROM sales
GROUP BY Категория
ORDER BY Выручка DESC;
"""

# Витрина 2: Динамика по месяцам + прирост к прошлому месяцу (оконная функция LAG)
query_monthly = """
WITH monthly_stats AS (
    SELECT 
        Месяц,
        COUNT(*) AS Заказов,
        ROUND(SUM(Сумма), 2) AS Выручка
    FROM sales
    GROUP BY Месяц
)
SELECT 
    Месяц,
    Заказов,
    Выручка,
    ROUND((Выручка - LAG(Выручка) OVER (ORDER BY Месяц)) * 100.0 / 
          LAG(Выручка) OVER (ORDER BY Месяц), 1) AS Прирост_к_прошлому_мес_проц
FROM monthly_stats
ORDER BY Месяц;
"""

df_cat = pd.read_sql(query_categories, conn)
df_month = pd.read_sql(query_monthly, conn)
conn.close()

# Расчет общих KPI для шапки дашборда
total_rev = clean_data["Сумма"].sum()
total_orders = len(clean_data)
avg_check = clean_data["Сумма"].mean()

# 4. OUTPUT: Экспорт в Excel
output_file = os.path.join(OUTPUT_DIR, "Executive_Dashboard.xlsx")
with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    df_cat.to_excel(writer, sheet_name="Дашборд", startrow=5, startcol=0, index=False)
    df_month.to_excel(writer, sheet_name="Дашборд", startrow=5, startcol=6, index=False)
    clean_data.to_excel(writer, sheet_name="База_данных", index=False)

# 5. ВИЗУАЛИЗАЦИЯ И ДИЗАЙН В OPENPYXL
wb = load_workbook(output_file)
ws = wb["Дашборд"]
ws.views.sheetView[0].showGridLines = True

# Стили оформления
header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True, size=11)
kpi_title_font = Font(color="595959", bold=True, size=10)
kpi_val_font = Font(color="1F4E78", bold=True, size=16)
kpi_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")

# Заголовок отчета
ws["A1"] = "АНАЛИТИЧЕСКИЙ ДАШБОРД ПО ПРОДАЖАМ"
ws["A1"].font = Font(size=16, bold=True, color="1F4E78")

# Отрисовка KPI-карточек (строки 3 и 4)
kpis = [
    ("A", "ОБЩАЯ ВЫРУЧКА", f"{total_rev:,.0f} ₽"),
    ("C", "ВСЕГО ЗАКАЗОВ", f"{total_orders:,}"),
    ("E", "СРЕДНИЙ ЧЕК", f"{avg_check:,.0f} ₽"),
    ("G", "КАТЕГОРИЙ ТОВАРОВ", f"{len(df_cat)}")
]

for col, title, val in kpis:
    ws[f"{col}3"] = title
    ws[f"{col}3"].font = kpi_title_font
    ws[f"{col}3"].fill = kpi_fill
    ws[f"{col}4"] = val
    ws[f"{col}4"].font = kpi_val_font
    ws[f"{col}4"].fill = kpi_fill

# Оформление шапок таблиц (6-я строка)
for col_idx in list(range(1, 6)) + list(range(7, 11)):
    cell = ws.cell(row=6, column=col_idx)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center")

# Автоподбор ширины столбцов
for column in ws.columns:
    max_length = 0
    col_letter = column[0].column_letter
    for cell in column:
        if cell.row >= 6 and cell.value:
            max_length = max(max_length, len(str(cell.value)))
    ws.column_dimensions[col_letter].width = max(max_length + 4, 15)

# ГРАФИК 1: Выручка по категориям (Столбчатая диаграмма)
bar = BarChart()
bar.title = "Выручка по категориям (₽)"
bar.title.layout = Layout(
    manualLayout=ManualLayout(
        x=0.25,
        y=0.30,
    )
)
bar.y_axis.title = "Выручка"
bar.x_axis.title = "Категории"
bar.width = 18
bar.height = 11

data_bar = Reference(ws, min_col=3, min_row=6, max_row=6 + len(df_cat))
cats_bar = Reference(ws, min_col=1, min_row=7, max_row=6 + len(df_cat))
bar.add_data(data_bar, titles_from_data=True)
bar.set_categories(cats_bar)
bar.legend = None

bar.dataLabels = DataLabelList()
bar.dataLabels.showVal = True
bar.dataLabels.showCatName = False
bar.dataLabels.showSerName = False
bar.dataLabels.showPercent = False
bar.dataLabels.showLeaderLines = False
bar.dataLabels.numFmt = "#,##0"

bar.layout = Layout(
    manualLayout=ManualLayout(
        x=0.14,
        y=0.16,
        w=0.82,
        h=0.64,
    )
)
bar.x_axis.delete = False
bar.y_axis.delete = False
ws.add_chart(bar, "A19")

# ГРАФИК 2: Доля категорий (Круговая диаграмма — только чистые проценты на секторах)
pie = PieChart()
pie.title = "Доля категорий в выручке"
pie.width = 14
pie.height = 11

data_pie = Reference(ws, min_col=3, min_row=6, max_row=6 + len(df_cat))
pie.add_data(data_pie, titles_from_data=True)
pie.set_categories(cats_bar)

pie.dataLabels = DataLabelList()
pie.dataLabels.showPercent = True
pie.dataLabels.showVal = False
pie.dataLabels.showCatName = False
pie.dataLabels.showSerName = False
ws.add_chart(pie, "H19")

# ГРАФИК 3: Динамика выручки по месяцам (Линейный график)
line = LineChart()
line.title = "Динамика выручки по месяцам (₽)"
line.title.layout = Layout(
    manualLayout=ManualLayout(
        x=0.22,
        y=0.30,
    )
)
line.y_axis.title = "Выручка"
line.x_axis.title = "Месяц"
line.width = 19
line.height = 11

data_line = Reference(ws, min_col=9, min_row=6, max_row=6 + len(df_month))
cats_line = Reference(ws, min_col=7, min_row=7, max_row=6 + len(df_month))
line.add_data(data_line, titles_from_data=True)
line.set_categories(cats_line)
line.legend = None

s1 = line.series[0]
s1.marker.symbol = "circle"
s1.marker.size = 7

line.layout = Layout(
    manualLayout=ManualLayout(
        x=0.14,
        y=0.16,
        w=0.82,
        h=0.64,
    )
)
line.x_axis.delete = False
line.y_axis.delete = False
ws.add_chart(line, "M19")

wb.save(output_file)
print("Успешно! Отчет сохранен в output/Executive_Dashboard.xlsx")
