from datetime import date
from io import BytesIO
from pathlib import Path
import tomllib

import pandas as pd
import pytest
from docx import Document

import streamlit_app as app


def test_standardise_columns_preserves_canonical_columns_and_maps_aliases():
    canonical = pd.DataFrame({"Item date": ["2025-01-01"], "Item name": ["Paid Premium"], "Item value": [4]})
    assert app.standardise_columns(canonical) is canonical

    aliased = pd.DataFrame({"EntryDate": ["2025-01-01"], "EntryType": ["Paid Premium"], "Amount": [4]})
    result = app.standardise_columns(aliased)
    assert {"Item date", "Item name", "Item value"}.issubset(result.columns)


@pytest.mark.parametrize("columns", [
    {"Item date": ["2025-01-01"], "Item value": [4]},
    {"Item name": ["Paid Premium"], "Item value": [4]},
])
def test_standardise_columns_rejects_missing_required_columns(columns):
    with pytest.raises(ValueError, match="colonne richieste"):
        app.standardise_columns(pd.DataFrame(columns))


def test_clipboard_parsing_is_case_insensitive_and_first_match_wins():
    blob = """contract number: first
Policyholder: Ada Di Salvatore
Permanent residence: Via Uno 1, Roma, Italia
Personal number: CF1
Contract number: final
"""
    assert app.parse_clipboard(blob) == {
        "contract": "first", "name": "Ada Di Salvatore", "addr": "Via Uno 1, Roma, Italia", "cf": "CF1"
    }
    assert app.split_addr("Via Uno 1, Roma, Italia") == ["Via Uno 1", "Roma", "Italia"]


def test_clipboard_parser_returns_empty_values_for_missing_labels():
    # The UI writes these values directly into session state, so absent labels
    # silently overwrite the associated client fields with empty strings.
    assert app.parse_clipboard("Policyholder: Ada") == {
        "contract": "", "name": "Ada", "addr": "", "cf": ""
    }


def test_aggregation_maps_aliases_signs_groups_sorts_and_hides_zero_rows():
    source = pd.DataFrame({
        "Item date": ["x"] * 7,
        "Item name": [
            "Paid Premium", "Acquisition cost deduction from regular premium",
            "Contract fee deduction from regular premium", "Investment return from insurance funds",
            "NOVIS Loyalty Bonus", "NOVIS Special Bonus", "Unknown movement",
        ],
        "Item value": [100, 10, -10, -5, 7, 9, 4],
    })
    tables = app.aggregate_tables(source)
    assert tables["T1"].to_dict("records") == [
        {"Label": "Costi di emissione e gestione", "Amount": 0.0},
        {"Label": "Capitalizzazione", "Amount": -5.0},
        {"Label": "Pagamenti dei Premi identificati", "Amount": 100.0},
        {"Label": "Unknown movement", "Amount": -4.0},
    ][1:]
    assert tables["T2"].to_dict("records") == [{"Label": "Bonus Fedeltà NOVIS", "Amount": 7.0}]
    assert tables["T3"].to_dict("records") == [{"Label": "NOVIS Special Bonus", "Amount": 9.0}]


def test_aggregation_drops_invalid_amounts_and_net_zero_rows():
    tables = app.aggregate_tables(pd.DataFrame({
        "Item date": ["x", "x", "x"],
        "Item name": ["Paid Premium", "Paid Premium", "Investment deduction"],
        "Item value": ["bad", 3, 0],
    }))
    assert tables["T1"].to_dict("records") == [{"Label": "Pagamenti dei Premi identificati", "Amount": 3.0}]


@pytest.mark.parametrize("raw_name", ["Stamp fee", "Stamp Duty Fee"])
def test_stamp_fee_aliases_keep_the_italian_document_label(raw_name):
    source = pd.DataFrame({
        "Item date": ["x"],
        "Item name": [raw_name],
        "Item value": [4.5],
    })
    tables = app.aggregate_tables(source)

    assert tables["T1"].to_dict("records") == [{"Label": "Imposta di bollo", "Amount": -4.5}]

    saved = Document(BytesIO(app.doc_to_bytes(app.build_doc(
        "Mario Rossi", "Via Uno 1, Roma", "RSSMRA", "CN-1", "30/06/2025", tables,
    ))))
    assert saved.tables[0].cell(0, 0).text == "Imposta di bollo"


def test_dates_formatting_and_recipient_copy():
    assert app.last_day_prev_month(date(2025, 3, 1)) == date(2025, 2, 28)
    assert app._fmt(1234.5) == "1.234,50 €"
    assert app.last_name("Ada Di Salvatore") == "Di Salvatore"
    assert app.make_intro("company", "Acme S.p.A.", "30/06/2025").startswith("Spettabile Acme S.p.A.,")


def test_build_doc_uses_module_relative_template_and_legacy_structure(monkeypatch, tmp_path):
    tables = {
        "T1": pd.DataFrame([{"Label": "Pagamenti dei Premi identificati", "Amount": 100.0}]),
        "T2": pd.DataFrame([{"Label": "Bonus Fedeltà NOVIS", "Amount": 7.0}]),
        "T3": pd.DataFrame([{"Label": "NOVIS Special Bonus", "Amount": 9.0}]),
    }
    monkeypatch.chdir(tmp_path)
    doc = app.build_doc("Mario Rossi", "Via Uno 1, Roma", "RSSMRA", "CN-1", "30/06/2025", tables)
    saved = Document(BytesIO(app.doc_to_bytes(doc)))

    # Three source tables plus the legacy one-row grand-total table.
    assert len(saved.tables) == 4
    assert [len(table.rows) for table in saved.tables] == [2, 2, 1, 1]
    assert "Egr. Sig. Mario Rossi" in [p.text for p in saved.paragraphs]
    assert saved.tables[-1].cell(0, 1).text == app._fmt(116.0)
    assert "Il team NOVIS" in [p.text for p in saved.paragraphs]


def test_progressive_disclosure_helpers_preserve_download_prerequisites():
    assert app.REQUIRED_CLIENT_FIELDS == ("name", "addr", "cf", "contract")
    assert app.client_fields_complete("Mario Rossi", "Via Uno 1", "RSSMRA", "CN-1")
    assert not app.client_fields_complete("Mario Rossi", "", "RSSMRA", "CN-1")
    assert app.workflow_missing_requirements(False, False) == [
        "il file movimenti", "i dati cliente obbligatori",
    ]
    assert app.workflow_missing_requirements(True, False) == ["i dati cliente obbligatori"]
    assert app.workflow_missing_requirements(True, True) == []


def test_sanitized_workbook_fixture_supports_upload_to_docx_path():
    fixture = Path(app.__file__).resolve().parent / "tests" / "fixtures" / "sanitized_movements.xlsx"
    exported_source = pd.read_excel(fixture)
    assert {"EntryDate", "EntryType", "Amount", "SourceName", "TargetName"}.issubset(exported_source.columns)

    source = app.standardise_columns(exported_source)
    assert app.EXPECTED_COLS.issubset(source.columns)
    tables = app.aggregate_tables(source)

    assert set(tables) == {"T1", "T2", "T3"}
    assert tables["T1"]["Label"].tolist() == [
        "Costi di emissione e gestione",
        "Pagamenti dei Premi identificati",
    ]
    assert app.client_fields_complete("Esempio Cliente", "Via Esempio 1, Roma, Italia", "TSTCLN80A01H501Z", "TEST-0001")
    assert app.last_day_prev_month(date(2025, 3, 1)) == date(2025, 2, 28)

    doc = app.build_doc(
        "Esempio Cliente", "Via Esempio 1, Roma, Italia", "TSTCLN80A01H501Z", "TEST-0001", "28/02/2025", tables,
    )
    assert len(app.doc_to_bytes(doc)) > 0


def test_polish_keeps_a_single_accessible_three_stage_streamlit_flow():
    source = Path(app.__file__).read_text(encoding="utf-8")

    for heading in ("Carica i movimenti", "Dati cliente", "Verifica e scarica"):
        assert heading in source
    assert "Importazione facoltativa dal sistema interno Apollon" in source
    assert "puoi compilare tutto manualmente" in source
    assert "La data di valorizzazione deve essere l'ultimo giorno del mese." in source
    assert "Dimensione massima: 200 MB" in source
    assert "pulsante del browser appare in inglese" in source
    assert 'st.columns(3)' in source
    assert 'type="primary"' in source
    assert "Next" not in source and "Back" not in source
    assert "st.tabs(" not in source and "st.navigation(" not in source


def test_restrained_theme_has_one_accessible_accent_and_mobile_rule():
    repo = Path(app.__file__).resolve().parent
    theme = tomllib.loads((repo / ".streamlit" / "config.toml").read_text(encoding="utf-8"))["theme"]
    assert theme == {
        "primaryColor": "#0f766e",
        "backgroundColor": "#f8fafc",
        "secondaryBackgroundColor": "#ffffff",
        "textColor": "#172033",
        "font": "sans serif",
    }
    config = tomllib.loads((repo / ".streamlit" / "config.toml").read_text(encoding="utf-8"))
    assert config["browser"]["gatherUsageStats"] is False
    assert contrast_ratio(theme["textColor"], theme["backgroundColor"]) >= 4.5
    assert contrast_ratio(theme["primaryColor"], theme["secondaryBackgroundColor"]) >= 3.0
    assert "@media (max-width: 767px)" in app.PAGE_CSS
    assert ":focus-visible" in app.PAGE_CSS


def test_language_selector_css_uses_live_streamlit_attributes_and_44px_targets():
    selector = (
        '[data-testid="stButtonGroup"] '
        '[data-baseweb="button-group"] '
        '> button[data-testid^="stBaseButton-segmented_control"]'
    )
    assert f"{selector} {{min-height: 44px" in app.PAGE_CSS


def contrast_ratio(first: str, second: str) -> float:
    def luminance(value: str) -> float:
        channels = [int(value[index:index + 2], 16) / 255 for index in (1, 3, 5)]
        linear = [channel / 12.92 if channel <= 0.04045 else ((channel + 0.055) / 1.055) ** 2.4 for channel in channels]
        return 0.2126 * linear[0] + 0.7152 * linear[1] + 0.0722 * linear[2]

    lighter, darker = sorted((luminance(first), luminance(second)), reverse=True)
    return (lighter + 0.05) / (darker + 0.05)
