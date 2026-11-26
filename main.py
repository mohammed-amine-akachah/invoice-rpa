import re
from pathlib import Path

import pandas as pd

INVOICES_DIR = Path("Factures")
REPORT_PATH = Path("rapport_factures.xlsx")
THRESHOLD = 1000
FIELDS = {
    "N°": "Numero",
    "Fournisseur": "Fournisseur",
    "Date": "Date",
    "Montant": "Montant",
}


def detect_invoices(folder):
    return sorted(folder.glob("*.txt"))


def extract_invoice(path):
    text = path.read_text(encoding="utf-8-sig")
    data = {}
    for column, label in FIELDS.items():
        match = re.search(rf"^{label}:[ \t]*(.+)$", text, re.MULTILINE)
        data[column] = match.group(1).strip() if match else None
    data["Montant"] = float(data["Montant"].replace("MAD", "").strip())
    return data


def load_invoices(folder):
    return pd.DataFrame([extract_invoice(p) for p in detect_invoices(folder)])


def decide_status(amount):
    return "Normal" if amount <= THRESHOLD else "À contrôler"


def generate_report(invoices, path):
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        invoices.to_excel(writer, index=False, sheet_name="Factures")
        sheet = writer.sheets["Factures"]
        for cell in sheet["D"][1:]:
            cell.number_format = '#,##0.00 "MAD"'
        for letter in "ABCDE":
            sheet.column_dimensions[letter].width = 18


if __name__ == "__main__":
    invoices = load_invoices(INVOICES_DIR)
    invoices["Statut"] = invoices["Montant"].apply(decide_status)
    generate_report(invoices, REPORT_PATH)
    print(invoices)