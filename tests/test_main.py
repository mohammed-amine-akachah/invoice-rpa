import pandas as pd
import pytest

import main

VALID = "Numero: F001\nFournisseur: ABC\nDate: 01/10/26\nMontant: 500 MAD\n"


@pytest.mark.parametrize("amount, status", [(1000, "Normal"), (1000.01, "À contrôler")])
def test_threshold(amount, status):
    assert main.decide_status(amount) == status


@pytest.mark.parametrize("value", ["abc MAD", "-5 MAD", "nan MAD"])
def test_invalid_amount(value):
    with pytest.raises(ValueError):
        main.parse_amount(value)


def test_extraction(tmp_path):
    path = tmp_path / "F001.txt"
    path.write_text(VALID, encoding="utf-8")
    data = main.extract_invoice(path)
    assert (data["N°"], data["Fournisseur"], data["Montant"]) == ("F001", "ABC", 500.0)


def test_invalid_files_are_skipped(tmp_path):
    (tmp_path / "ok.txt").write_text(VALID, encoding="utf-8")
    (tmp_path / "unreadable.txt").write_bytes(b"\xff\xfe\x81")
    (tmp_path / "missing.txt").write_text("Numero: F002\n", encoding="utf-8")
    assert list(main.load_invoices(tmp_path)["N°"]) == ["F001"]


def test_report_and_sorting(tmp_path):
    (tmp_path / "F001.txt").write_text(VALID, encoding="utf-8")
    invoices = main.load_invoices(tmp_path)
    invoices["Statut"] = invoices["Montant"].apply(main.decide_status)
    report = tmp_path / "report.xlsx"
    main.generate_report(invoices, report)
    main.classify_invoices(invoices, tmp_path)
    assert list(pd.read_excel(report)["Statut"]) == ["Normal"]
    assert (tmp_path / "Traitees" / "F001.txt").exists()


def test_message():
    invoice = {"N°": "F002", "Fournisseur": "Atlas", "Montant": 1500.0}
    message = main.build_message(invoice, "bot@example.com", "manager@example.com")
    assert message["To"] == "manager@example.com"
    assert "1500.00 MAD" in message.get_content()