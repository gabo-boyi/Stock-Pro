import json
import os

import openpyxl


def update_compradores():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    root_dir = os.path.dirname(base_dir)
    source_xlsx = os.path.join(root_dir, "codigos comprador.xlsx")
    compradores_json = os.path.join(base_dir, "compradores.json")

    if not os.path.exists(source_xlsx):
        print(f"Error: Excel file not found at {source_xlsx}")
        return

    wb = openpyxl.load_workbook(source_xlsx, data_only=True)
    ws = wb.active

    compradores = {}
    skipped_blank = 0

    for row in ws.iter_rows(min_row=2, values_only=True):
        code, _producto, _proveedor, comprador = (row + (None,) * 4)[:4]
        code = str(code).strip() if code is not None else ""
        comprador = str(comprador).strip() if comprador is not None else ""

        if not code:
            continue
        if not comprador:
            skipped_blank += 1
            continue

        compradores[code] = comprador

    with open(compradores_json, "w", encoding="utf-8") as f:
        json.dump(compradores, f, indent=4, ensure_ascii=False)

    print(f"Successfully synced {len(compradores)} codigos from {source_xlsx}")
    print(f"Skipped {skipped_blank} rows without comprador assigned")
    print(f"Updated: {compradores_json}")


if __name__ == "__main__":
    update_compradores()
