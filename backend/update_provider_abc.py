import json
import os

import openpyxl


def update_provider_abc():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    root_dir = os.path.dirname(base_dir)
    source_xlsx = os.path.join(root_dir, "abc proveedor.xlsx")
    output_json = os.path.join(base_dir, "clasificacion_proveedores_abc.json")

    if not os.path.exists(source_xlsx):
        print(f"Error: Excel file not found at {source_xlsx}")
        return

    wb = openpyxl.load_workbook(source_xlsx, data_only=True)
    ws = wb.active

    classification = {}

    for row in ws.iter_rows(min_row=2, values_only=True):
        provider, category = (row + (None, None))[:2]
        provider = str(provider).strip() if provider is not None else ""
        category = str(category).strip().upper() if category is not None else ""

        if not provider or not category:
            continue

        classification[provider.upper()] = category

    with open(output_json, "w", encoding="utf-8") as f:
        json.dump(classification, f, indent=4, ensure_ascii=False)

    print(f"Successfully synced {len(classification)} proveedores from {source_xlsx}")
    print(f"Updated: {output_json}")


if __name__ == "__main__":
    update_provider_abc()
