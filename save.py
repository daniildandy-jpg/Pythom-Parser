import re
import math
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font


# ====== НАСТРОЙКИ КОЛОНОК ======
# Excel: E,F,G,H,I -> 0-based индексы: 4,5,6,7,8
COL_E, COL_F, COL_G, COL_H, COL_I = 4, 5, 6, 7, 8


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

    s = str(x).replace("\u00A0", "").replace(" ", "").replace(",", ".")
    s = re.sub(r"[^\d.\-]", "", s)
    if s in ("", ".", "-", "-."):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def build_part_no(e_val, f_val):
    e = norm_text(e_val)
    f = norm_text(f_val)

    if not e and not f:
        return ""

    if e and f:
        if f.startswith(("-", "/", ".")) or e.endswith(("-", "/", ".")):
            return f"{e}{f}"
        return f"{e} {f}".strip()

    return e or f


def is_likely_part_no(s: str) -> bool:
    s = norm_text(s).upper()
    if len(s) < 4:
        return False

    # должен содержать буквы и цифры
    if not re.search(r"[A-Z]", s) or not re.search(r"\d", s):
        return False

    # обычно у part no нет длинных фраз
    if s.count(" ") > 1:
        return False

    # отсекаем заголовки
    if s in ("PART NO", "PART#", "PART NUMBER", "P/N", "PN"):
        return False

    # мусорные слова (можешь расширить)
    bad = ["SCHENKER", "DHL", "UPS", "INVOICE", "REMARK", "TERMS", "SERVICE", "CARRIER", "CUSTOMER"]
    if any(b in s for b in bad):
        return False

    return True


# ---------- ЧТЕНИЕ EXCEL (.xls / .xlsx) ----------
def read_any_excel(path: Path):
    ext = path.suffix.lower()

    if ext == ".xls":
        return pd.read_excel(path, sheet_name=0, header=None, engine="xlrd")

    if ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        # Обычно это zip (xlsx). Но иногда файл "не zip file" (переименованный .xls / битый)
        try:
            return pd.read_excel(path, sheet_name=0, header=None, engine="openpyxl")
        except Exception:
            # fallback: попробовать xlrd (иногда помогает, если это фактически .xls)
            return pd.read_excel(path, sheet_name=0, header=None, engine="xlrd")

    if ext == ".xlsb":
        raise ValueError(f"{path.name}: формат .xlsb не поддержан этим кодом (нужен pyxlsb).")

    raise ValueError(f"{path.name}: неизвестное расширение {ext}")


# ---------- ИЗВЛЕЧЕНИЕ ДАННЫХ ----------
def extract_items_from_df(df):
    rows = []
    for r in range(len(df)):
        e = df.iat[r, COL_E] if df.shape[1] > COL_E else None
        f = df.iat[r, COL_F] if df.shape[1] > COL_F else None
        g = df.iat[r, COL_G] if df.shape[1] > COL_G else None
        h = df.iat[r, COL_H] if df.shape[1] > COL_H else None
        i = df.iat[r, COL_I] if df.shape[1] > COL_I else None

        part_no = build_part_no(e, f)
        qty_ordered = to_number(g)
        shipped = to_number(h)
        unit_price = to_number(i)

        # Берём только строки товара: PART NO + ORDERED + UNIT PRICE
        if not is_likely_part_no(part_no):
            continue
        if qty_ordered is None or unit_price is None:
            continue

        rows.append({
            "PART NO": part_no.strip(),
            "QUANTITY ORDERED": qty_ordered,
            "SHIPPED": shipped,
            "UNIT PRICE": unit_price,
        })
    return rows


# ---------- ОСНОВНОЙ ЗАПУСК ----------
def run(input_folder: str = ".", output_file: str = "DATA2.xlsx"):
    folder = Path(input_folder)

    all_rows = []
    processed = 0
    skipped = 0

    # берём только файлы excel-типов
    for p in sorted(folder.iterdir()):
        if not p.is_file():
            continue
        if p.suffix.lower() not in (".xls", ".xlsx", ".xlsm", ".xltx", ".xltm", ".xlsb"):
            continue

        print(f"Processing: {p.name}")
        try:
            df = read_any_excel(p)
        except Exception as e:
            print(f"⚠️ Skip {p.name}: {e}")
            skipped += 1
            continue

        all_rows.extend(extract_items_from_df(df))
        processed += 1

    out_path = folder / output_file

    # ----- СОХРАНЕНИЕ В НУЖНОЙ СТРУКТУРЕ (openpyxl) -----
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        # создать видимый лист DATA
        pd.DataFrame().to_excel(writer, sheet_name="DATA", index=False)

        wb = writer.book
        ws = wb["DATA"]

        bold_font = Font(bold=True)
        center = Alignment(horizontal="center", vertical="center", wrap_text=True)

        # A1 = 25_11
        ws["A1"] = "25_11"
        ws["A1"].font = bold_font
        ws["A1"].alignment = center

        # B1:C1 merged -> QUANTITY
        ws.merge_cells("B1:C1")
        ws["B1"] = "QUANTITY"
        ws["B1"].font = bold_font
        ws["B1"].alignment = center

        # Заголовки на 2-й строке
        ws["A2"] = "PART NO"
        ws["A2"].font = bold_font
        ws["A2"].alignment = center

        ws["B2"] = "ORDERED"
        ws["B2"].font = bold_font
        ws["B2"].alignment = center

        ws["C2"] = "SHIPPED"
        ws["C2"].font = bold_font
        ws["C2"].alignment = center

        ws["D2"] = "UNIT PRICE"
        ws["D2"].font = bold_font
        ws["D2"].alignment = center

        # Данные начиная с 3-й строки
        start_row = 3
        for idx, row in enumerate(all_rows):
            r = start_row + idx
            ws[f"A{r}"] = row["PART NO"]
            ws[f"B{r}"] = row["QUANTITY ORDERED"]
            ws[f"C{r}"] = row["SHIPPED"]
            ws[f"D{r}"] = row["UNIT PRICE"]

        # ширины колонок
        ws.column_dimensions["A"].width = 26
        ws.column_dimensions["B"].width = 12
        ws.column_dimensions["C"].width = 12
        ws.column_dimensions["D"].width = 14

    print(f"\n✅ Saved: {out_path}")
    print(f"✅ Files processed: {processed}, skipped: {skipped}")
    print(f"✅ Rows extracted: {len(all_rows)}")


if __name__ == "__main__":
    run(input_folder=".", output_file="DATA2.xlsx")
