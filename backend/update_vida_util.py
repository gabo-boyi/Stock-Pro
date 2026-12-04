import json
import os

import openpyxl


def update_vida_util():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    root_dir = os.path.dirname(base_dir)
    source_xlsx = os.path.join(root_dir, "vita util prod ati 17.09.26.xlsx")
    vida_util_json = os.path.join(base_dir, "vida_util.json")

    if not os.path.exists(source_xlsx):
        print(f"Error: Excel file not found at {source_xlsx}")
        return

    wb = openpyxl.load_workbook(source_xlsx, data_only=True, read_only=True)
    ws = wb["Hoja1"]

    def clean_code(value):
        if value is None:
            return ""
        if isinstance(value, float) and value.is_integer():
            value = int(value)
        return str(value).strip()

    vida_util = {}
    skipped_blank = 0

    for row in ws.iter_rows(min_row=2, values_only=True):
        codigo, _producto, op_dias = (row + (None,) * 3)[:3]
        code = clean_code(codigo)

        if not code:
            continue
        if op_dias in (None, ""):
            skipped_blank += 1
            continue

        try:
            dias = float(op_dias)
        except (TypeError, ValueError):
            skipped_blank += 1
            continue

        vida_util[code] = dias

    with open(vida_util_json, "w", encoding="utf-8") as f:
        json.dump(vida_util, f, indent=4, ensure_ascii=False)

    print(f"Successfully synced {len(vida_util)} codigos from {source_xlsx}")
    print(f"Skipped {skipped_blank} rows sin VIDA UTIL OPERATIVA (DIAS) asignada")
    print(f"Updated: {vida_util_json}")


if __name__ == "__main__":
    update_vida_util()
