import os
import re
from datetime import datetime

import pandas as pd
import pdfplumber
import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.styles import Font


FOLDER_PATH = "PDF"
concurrent_date = datetime.now().strftime("%d.%m.%Y")
OUTPUT_FILE = f"Чеки от {concurrent_date}.xlsx"


# РЕГУЛЯРКИ
# Имя файла: Лебедева 17.04.2026.pdf
filename_pattern = re.compile(
    r"^(.*?)\s+(\d{2}\.\d{2}\.\d{4})\.pdf$",
    re.IGNORECASE
)
# Ссылка внутри PDF
link_pattern = re.compile(
    r"https?://receipt\.wb\.ru\S+|receipt\.wb\.ru\S+",
    re.IGNORECASE
)
# Чек №2539
receipt_number_pattern = re.compile(r"Чек\s*№\s*(\d+)", re.IGNORECASE)


# СОЗДАЕМ ПАПКУ ЕСЛИ НЕТ
if not os.path.exists(FOLDER_PATH):
    os.makedirs(FOLDER_PATH)
    print(f"Создана папка: {FOLDER_PATH}")
    print("Положите туда PDF-файлы и запустите программу снова.")
    input("Enter для выхода...")
    exit()

# СОБИРАЕМ PDF
pdf_files = [
    f for f in os.listdir(FOLDER_PATH)
    if f.lower().endswith(".pdf")
]

if not pdf_files:
    print("В папке pdfs нет PDF-файлов")
    input("Enter для выхода...")
    exit()


# ОБРАБОТКА PDF
rows = []

for filename in pdf_files:

    print(f"\nОбработка: {filename}")

    file_match = filename_pattern.match(filename)

    if not file_match:
        print("Неверное имя файла")
        continue

    surname = file_match.group(1).strip()
    # date_str = file_match.group(2)

    # Настоящая Excel дата
    # date_value = datetime.strptime(date_str, "%d.%m.%Y")

    pdf_path = os.path.join(FOLDER_PATH, filename)

    found_link = ""

    # ЧИТАЕМ PDF
    try:
        with pdfplumber.open(pdf_path) as pdf:

            text = ""

            if pdf.pages:
                text = pdf.pages[0].extract_text() or ""

            link_match = link_pattern.search(text)

            if link_match:
                found_link = link_match.group(0)

                if not found_link.startswith("http"):
                    found_link = "https://" + found_link

            else:
                print("Ссылка не найдена")
                continue

    except Exception as e:
        print(f"Ошибка PDF: {e}")
        continue

    print(f"Ссылка: {found_link}")


    #HTML
    try:
        response = requests.get(found_link, timeout=30)
        response.raise_for_status()

        html = response.text

    except Exception as e:
        print(f"Ошибка загрузки HTML: {e}")
        continue

    # ПАРСИМ HTML
    soup = BeautifulSoup(html, "html.parser")

    date_value = None


    # № ЧЕКА + дата
    receipt_number = ""

    header_gray = soup.select_one(".check-header-column.gray")
    # Дата
    if header_gray:
        header_text = header_gray.get_text("\n", strip=True)

        # первая строка = дата и время
        first_line = header_text.split("\n")[0].strip()

        try:
            date_value = datetime.strptime(first_line, "%Y-%m-%d %H:%M")
        except ValueError:
            print(f"Не удалось распознать дату: {first_line}")

    if header_gray:
        header_text = header_gray.get_text(" ", strip=True)
        receipt_match = receipt_number_pattern.search(header_text)
        if receipt_match:
            receipt_number = receipt_match.group(1)

    # ТОВАРЫ

    items = soup.select(".products-item")
    print(f"Товаров найдено: {len(items)}")
    for item in items:
        try:
            # НОМЕНКЛАТУРА
            nomenclature = ""

            name_block = item.select_one(
                ".products-cell.products-cell_name.w-100.first"
            )

            if name_block:

                value_div = name_block.select_one(
                    ".products-prop-value"
                )

                if value_div:

                    # Берем только текст самого div
                    # без вложенного srid div
                    nomenclature = ""

                    for content in value_div.contents:

                        if isinstance(content, str):
                            nomenclature += content.strip()

                    nomenclature = nomenclature.strip()


            # SRID
            srid = ""

            srid_div = item.select_one(".products-prop-value.gray")

            if srid_div:
                srid = srid_div.get_text(" ", strip=True)

            # СУММА
            amount = ""

            amount_block = item.select_one(
                ".products-cell.products-cell_cost"
            )

            if amount_block:

                amount_div = amount_block.select_one(
                    ".products-prop-value"
                )

                if amount_div:
                    amount = amount_div.get_text(strip=True)


            # ОРГАНИЗАЦИЯ
            organization = ""

            org_div = item.select_one(
                ".products-supplier-name.gray"
            )

            if org_div:
                organization = org_div.get_text(" ", strip=True)

            # Если вообще нет данных — пропускаем
            if (
                not nomenclature
                and not srid
                and not amount
            ):
                continue


            # СОХРАНЯЕМ СТРОКУ

            rows.append({
                "Фамилия": surname,
                "Дата": date_value,
                "№ чека": receipt_number,
                "Сумма": amount,
                "Номенклатура": nomenclature,
                "srid": srid,
                "Организация": organization,
                "Ссылка на чек": found_link
            })

        except Exception as e:
            print(f"Ошибка товара: {e}")


# СОХРАНЯЕМ EXCEL

if not rows:
    print("Нет данных для сохранения")
    input("Enter для выхода...")
    exit()

df = pd.DataFrame(rows)

with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
    df.to_excel(writer, index=False, sheet_name="Чеки")


# ФОРМАТИРОВАНИЕ EXCEL

wb = load_workbook(OUTPUT_FILE)
ws = wb["Чеки"]

# Формат даты
for cell in ws["B"][1:]:
    cell.number_format = "dd.mm.yyyy"

# Кликабельные ссылки
for cell in ws["H"][1:]:

    if cell.value:
        cell.hyperlink = cell.value
        cell.font = Font(
            color="0000FF",
            underline="single"
        )

# Ширина колонок
widths = {
    "A": 25,
    "B": 15,
    "C": 12,
    "D": 15,
    "E": 70,
    "F": 45,
    "G": 40,
    "H": 100
}

for col, width in widths.items():
    ws.column_dimensions[col].width = width

wb.save(OUTPUT_FILE)

print(f"\nГотово: {OUTPUT_FILE}")

input("Нажмите Enter для выхода...")




# # Папка с PDF
# FOLDER_PATH = "PDF"
#
# # Регулярка для имени файла
# # Пример:
# # Лебедева 17.04.2026.pdf
# filename_pattern = re.compile(
#     r"^(.*?)\s+(\d{2}\.\d{2}\.\d{4})\.pdf$",
#     re.IGNORECASE
# )
#
# # Регулярка для поиска ссылки
# link_pattern = re.compile(
#     r"https?://receipt\.wb\.ru\S+|receipt\.wb\.ru\S+",
#     re.IGNORECASE
# )
#
# rows = []
#
# # Проверка существования папки
# if not os.path.exists(FOLDER_PATH):
#     os.makedirs(FOLDER_PATH)
#     print(f"Создана папка: {FOLDER_PATH}")
#     print("Положите туда PDF-файлы и запустите программу снова.")
#     input("Нажмите Enter для выхода...")
#     exit()
#
# files = [f for f in os.listdir(FOLDER_PATH) if f.lower().endswith('.pdf')]
#
# if not files:
#     print("В папке pdfs нет PDF-файлов")
#     input("Нажмите Enter для выхода...")
#     exit()
#
# for filename in files:
#     file_match = filename_pattern.match(filename)
#
#     if not file_match:
#         print(f"Пропущен файл с неверным форматом имени: {filename}")
#         continue
#
#     surname = file_match.group(1).strip()
#     date_str = file_match.group(2)
#
#     # Преобразуем в настоящую дату Excel
#     date_value = datetime.strptime(date_str, "%d.%m.%Y")
#
#     pdf_path = os.path.join(FOLDER_PATH, filename)
#
#     found_link = ""
#
#     try:
#         with pdfplumber.open(pdf_path) as pdf:
#             text = ""
#
#             # Берём текст первой страницы
#             if pdf.pages:
#                 text = pdf.pages[0].extract_text() or ""
#
#             # Ищем ссылку
#             link_match = link_pattern.search(text)
#
#             if link_match:
#                 found_link = link_match.group(0)
#
#                 # Если ссылка без https
#                 if not found_link.startswith("http"):
#                     found_link = "https://" + found_link
#
#     except Exception as e:
#         print(f"Ошибка чтения {filename}: {e}")
#
#     rows.append({
#         "Фамилия": surname,
#         "Дата": date_value,
#         "Ссылка": found_link
#     })
#
# # Создаём DataFrame
# _df = pd.DataFrame(rows)
#
# # Имя Excel файла
# output_file = "Чеки.xlsx"
#
# # Сохраняем в Excel
# with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
#     _df.to_excel(writer, index=False, sheet_name="Чеки")
#
# # Открываем Excel для форматирования
# wb = load_workbook(output_file)
# ws = wb["Чеки"]
#
# # Формат даты Excel
# for cell in ws["B"][1:]:
#     cell.number_format = "dd.mm.yyyy"
#
# # Делаем ссылки кликабельными
# for cell in ws["C"][1:]:
#     if cell.value:
#         cell.hyperlink = cell.value
#         cell.font = Font(color="0000FF", underline="single")
#
# # Ширина колонок
# ws.column_dimensions["A"].width = 30
# ws.column_dimensions["B"].width = 15
# ws.column_dimensions["C"].width = 100
#
# wb.save(output_file)
#
# print(f"Готово! Создан файл: {output_file}")
# input("Нажмите Enter для выхода...")




'''Структура папок
project/
│
├── script.py
├── pdfs/
│   ├── Лебедева 17.04.2026.pdf
│   ├── Иванов 01.05.2026.pdf
│   └── ...
Установка библиотек
pip install pandas openpyxl+
Упаковка в EXE
Установить PyInstaller:
pip install pyinstaller +

парсер pdf
pip install pandas openpyxl pdfplumber

Собрать exe:
pyinstaller --onefile script.py
После сборки exe появится в папке:
dist/script.exe
'''