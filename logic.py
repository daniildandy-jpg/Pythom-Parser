import re
import math
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font


# ====== НАСТРОЙКИ ======
SUPPORTED_EXTENSIONS = {".xls", ".xlsx", ".xlsm", ".xltx", ".xltm"}
# Если захочешь поддержать .xlsb, нужен pyxlsb

# Excel: E,F,G,H,I -> 0-based индексы: 4,5,6,7,8
COL_PART_1 = 4
COL_PART_2 = 5
COL_QTY_ORDERED = 6
COL_SHIPPED = 7
COL_UNIT_PRICE = 8

BAD_PART_KEYWORDS = {
    "SCHENKER",
    "DHL",
    "UPS",
    "INVOICE",
    "REMARK",
    "TERMS",
    "SERVICE",
    "CARRIER",
    "CUSTOMER",
}


# ---------- ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ ----------
def norm_text(x):
    if x is None or (isinstance(x, float) and math.isnan(x)):
        return ""
    s = str(x).strip()
    return re.sub(r"\s+", " ", s)


def to_number(x):
    if x is None or (isinstance(x, float) and math.isnan(x)):
        return None

    if isinstance(x, (int, float)) and not (isinstance(x, float) and math.isnan(x)):
        return float(x)

    s = str(x).strip()
    s = s.replace("\u00A0", "")
    s = s.replace(" ", "")
    s = s.replace(",", ".")
    s = re.sub(r"[^\d.\-]", "", s)

    if s in ("", ".", "-", "-."):
        return None

    try:
        return float(s)
    except ValueError:
        return None


def build_part_no(part_1_val, part_2_val):
    part_1 = norm_text(part_1_val)
    part_2 = norm_text(part_2_val)

    if not part_1 and not part_2:
        return ""

    if part_1 and part_2:
        if part_2.startswith(("-", "/", ".")) or part_1.endswith(("-", "/", ".")):
            return f"{part_1}{part_2}"
        return f"{part_1} {part_2}".strip()

    return part_1 or part_2


def is_likely_part_no(value: str) -> bool:
    s = norm_text(value).upper()

    if len(s) < 4:
        return False

    # Должен содержать буквы и цифры
    if not re.search(r"[A-Z]", s) or not re.search(r"\d", s):
        return False

    # Обычно у PART NO нет длинных фраз
    if s.count(" ") > 1:
        return False

    # Отсекаем заголовки
    if s in {"PART NO", "PART#", "PART NUMBER", "P/N", "PN"}:
        return False

    # Отсекаем служебные слова
    if any(bad_word in s for bad_word in BAD_PART_KEYWORDS):
        return False

    return True


def get_cell(df, row_index, col_index):
    if row_index < len(df) and col_index < df.shape[1]:
        return df.iat[row_index, col_index]
    return None


# ---------- ЧТЕНИЕ EXCEL (.xls / .xlsx) ----------
def read_any_excel(path: Path):
    ext = path.suffix.lower()

    if ext == ".xls":
        return pd.read_excel(path, sheet_name=0, header=None, engine="xlrd")

    if ext in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
        try:
            return pd.read_excel(path, sheet_name=0, header=None, engine="openpyxl")
        except Exception:
            # fallback: иногда файл имеет неверное расширение
            return pd.read_excel(path, sheet_name=0, header=None, engine="xlrd")

    raise ValueError(f"{path.name}: unsupported extension {ext}")


# ---------- ИЗВЛЕЧЕНИЕ ДАННЫХ ----------
def extract_items_from_df(df):
    rows = []

    for row_index in range(len(df)):
        part_1 = get_cell(df, row_index, COL_PART_1)
        part_2 = get_cell(df, row_index, COL_PART_2)
        qty_ordered = get_cell(df, row_index, COL_QTY_ORDERED)
        shipped = get_cell(df, row_index, COL_SHIPPED)
        unit_price = get_cell(df, row_index, COL_UNIT_PRICE)

        part_no = build_part_no(part_1, part_2)
        qty_ordered_num = to_number(qty_ordered)
        shipped_num = to_number(shipped)
        unit_price_num = to_number(unit_price)

        # Берём только строки товара: PART NO + ORDERED + UNIT PRICE
        if not is_likely_part_no(part_no):
            continue

        if qty_ordered_num is None or unit_price_num is None:
            continue

        rows.append(
            {
                "PART NO": part_no.strip(),
                "QUANTITY ORDERED": qty_ordered_num,
                "SHIPPED": shipped_num,
                "UNIT PRICE": unit_price_num,
            }
        )

    return rows


# ---------- СОХРАНЕНИЕ ИТОГОВОГО EXCEL ----------
def save_output_excel(rows, out_path: Path):
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        pd.DataFrame().to_excel(writer, sheet_name="DATA", index=False)

        wb = writer.book
        ws = wb["DATA"]

        bold_font = Font(bold=True)
        center = Alignment(horizontal="center", vertical="center", wrap_text=True)

        # Верхняя шапка
        ws["A1"] = "25_11"
        ws["A1"].font = bold_font
        ws["A1"].alignment = center

        ws.merge_cells("B1:C1")
        ws["B1"] = "QUANTITY"
        ws["B1"].font = bold_font
        ws["B1"].alignment = center

        # Заголовки
        headers = {
            "A2": "PART NO",
            "B2": "ORDERED",
            "C2": "SHIPPED",
            "D2": "UNIT PRICE",
        }

        for cell, value in headers.items():
            ws[cell] = value
            ws[cell].font = bold_font
            ws[cell].alignment = center

        # Данные
        start_row = 3
        for idx, row in enumerate(rows):
            excel_row = start_row + idx
            ws[f"A{excel_row}"] = row["PART NO"]
            ws[f"B{excel_row}"] = row["QUANTITY ORDERED"]
            ws[f"C{excel_row}"] = row["SHIPPED"]
            ws[f"D{excel_row}"] = row["UNIT PRICE"]

        # Ширины колонок
        ws.column_dimensions["A"].width = 26
        ws.column_dimensions["B"].width = 12
        ws.column_dimensions["C"].width = 12
        ws.column_dimensions["D"].width = 14


# ---------- ОСНОВНОЙ ЗАПУСК ----------
def run(input_folder: str = ".", output_file: str = "DATA2.xlsx"):
    folder = Path(input_folder)

    if not folder.exists() or not folder.is_dir():
        raise ValueError(f"Folder not found: {folder}")

    all_rows = []
    processed = 0
    skipped = 0
    errors = []

    for path in sorted(folder.iterdir()):
        if not path.is_file():
            continue

        # пропускаем итоговый файл
        if path.name.lower() == output_file.lower():
            continue

        if path.suffix.lower() not in SUPPORTED_EXTENSIONS:
            continue

        print(f"Processing: {path.name}")

        try:
            df = read_any_excel(path)
            extracted_rows = extract_items_from_df(df)
            all_rows.extend(extracted_rows)
            processed += 1
        except Exception as e:
            skipped += 1
            errors.append(
                {
                    "file": path.name,
                    "error": str(e),
                }
            )
            print(f"⚠️ Skip {path.name}: {e}")

    out_path = folder / output_file
    save_output_excel(all_rows, out_path)

    result = {
        "output_path": str(out_path),
        "processed_files": processed,
        "skipped_files": skipped,
        "rows_extracted": len(all_rows),
        "errors": errors,
    }

    return result


def main():
    # Пока имя выходного файла захардкожено.
    # Позже здесь можно будет подставлять имя,
    # которое пользователь выберет в интерфейсе программы.
    result = run(input_folder=".", output_file="DATA2.xlsx")

    print(f"\n✅ Saved: {result['output_path']}")
    print(f"✅ Files processed: {result['processed_files']}")
    print(f"✅ Files skipped: {result['skipped_files']}")
    print(f"✅ Rows extracted: {result['rows_extracted']}")

    if result["errors"]:
        print("\n⚠️ Errors:")
        for err in result["errors"]:
            print(f" - {err['file']}: {err['error']}")


if __name__ == "__main__":
    main()