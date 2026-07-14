from hashlib import sha256
from io import BytesIO
from pathlib import Path

import pandas as pd
import pytest
from docx import Document
from streamlit.testing.v1 import AppTest

import streamlit_app as app


EXPECTED_TEMPLATE_SHA256 = "00fc7245c29a78fee5033f895f8e43aa5503e93c84befee7f69c4f62276b0395"


def test_ui_copy_has_exact_key_parity_and_italian_default():
    assert set(app.UI_COPY) == {"it", "sk", "en"}
    assert set(app.UI_COPY["it"]) == set(app.UI_COPY["sk"])
    assert set(app.UI_COPY["it"]) == set(app.UI_COPY["en"])
    assert app.ui_copy("unknown") is app.UI_COPY["it"]
    assert app.ui_copy("it")["page_title"] == "Generatore Lettera Valorizzazione"
    assert app.ui_copy("sk")["page_title"] == "Generátor listu o hodnote zmluvy"
    assert app.ui_copy("en")["page_title"] == "Valuation Letter Generator"


@pytest.mark.parametrize(
    ("language", "expected"),
    [
        ("it", {
            "client_helper": "I campi contrassegnati con * sono obbligatori. L'importazione dal sistema interno (Apollon) è facoltativa: puoi compilare tutto manualmente.",
            "clipboard_heading": "**Importazione facoltativa dal sistema interno Apollon**",
            "file_error": "Errore nel file: {error}",
            "download_required": "Per abilitare il download, completa {missing}.",
        }),
        ("sk", {
            "page_title": "Generátor listu o hodnote zmluvy",
            "upload_label": "Súbor s pohybmi (movements) *",
            "client_helper": "Polia označené * sú povinné. Import z interného systému (Apollon) je voliteľný: všetko môžete vyplniť aj ručne.",
            "clipboard_heading": "**Voliteľný import z interného systému Apollon**",
            "total_t1": "Celková suma (bez NOVIS vernostného bonusu a špeciálneho bonusu)",
            "total_t2": "NOVIS vernostný bonus so zhodnotením",
            "file_error": "Chyba v súbore: {error}",
            "download_required": "Ak chcete povoliť stiahnutie, doplňte: {missing}.",
        }),
        ("en", {
            "language_selector": "Interface language",
            "page_title": "Valuation Letter Generator",
            "purpose": "Upload transactions, check the client data and generate the Word letter.",
            "clipboard_heading": "**Optional import from the internal system Apollon**",
            "upload_required": "To continue, upload the transaction file. Client data and the download will be available below.",
            "file_error": "File error: {error}",
            "missing_columns": "The file does not contain the required columns.",
            "download_required": "To enable the download, complete: {missing}.",
            "missing_file": "the transaction file",
            "missing_client": "the required client data",
        }),
    ],
)
def test_founder_reviewed_required_copy_and_markup_are_exact(language, expected):
    copy = app.ui_copy(language)
    for key, value in expected.items():
        assert copy[key] == value
    assert copy["file_error"].count("{error}") == 1
    assert copy["download_required"].count("{missing}") == 1
    assert copy["clipboard_heading"].startswith("**")
    assert copy["clipboard_heading"].endswith("**")


def test_visible_language_selector_switches_all_locales_and_keeps_italian_default():
    app_test = AppTest.from_file(str(Path(app.__file__))).run()
    assert app_test.exception == []
    assert app_test.button_group[0].label == "Lingua dell'interfaccia"
    assert app_test.button_group[0].value == "it"

    # Streamlit's test API uses a one-item list for segmented-control state.
    app_test.button_group[0].set_value(["sk"]).run()
    assert app_test.exception == []
    assert app_test.button_group[0].label == "Jazyk rozhrania"
    assert app_test.button_group[0].value == "sk"
    assert [title.value for title in app_test.title] == ["Generátor listu o hodnote zmluvy"]
    assert [message.value for message in app_test.info] == [
        "Ak chcete pokračovať, nahrajte súbor s pohybmi. Údaje klienta a stiahnutie budú k dispozícii nižšie."
    ]

    app_test.button_group[0].set_value(["en"]).run()
    assert app_test.exception == []
    assert app_test.button_group[0].label == "Interface language"
    assert app_test.button_group[0].value == "en"
    assert [title.value for title in app_test.title] == ["Valuation Letter Generator"]
    assert [message.value for message in app_test.info] == [
        "To continue, upload the transaction file. Client data and the download will be available below."
    ]


def test_slovak_copy_covers_ui_feedback_and_display_only_preview():
    assert app.workflow_missing_requirements(False, False, "sk") == [
        "súbor s pohybmi",
        "povinné údaje klienta",
    ]
    assert app.localized_file_error(ValueError("Il file non contiene le colonne richieste."), "sk") == (
        "Chyba v súbore: Súbor neobsahuje požadované stĺpce."
    )

    source = pd.DataFrame([{"Label": "Pagamenti dei Premi identificati", "Amount": 12.5}])
    preview = app.preview_table(source, "sk")
    assert preview.columns.tolist() == ["Položka", "Suma"]
    assert preview.iloc[0].to_dict() == {
        "Položka": "Pagamenti dei Premi identificati",
        "Suma": app._fmt(12.5),
    }
    assert source.columns.tolist() == ["Label", "Amount"]
    assert source.iloc[0].to_dict() == {"Label": "Pagamenti dei Premi identificati", "Amount": 12.5}
    assert app.preview_total_label("T1", "sk") == "Celková suma (bez NOVIS vernostného bonusu a špeciálneho bonusu)"


def test_english_copy_covers_ui_feedback_and_display_only_preview():
    assert app.workflow_missing_requirements(False, False, "en") == [
        "the transaction file",
        "the required client data",
    ]
    assert app.localized_file_error(ValueError("Il file non contiene le colonne richieste."), "en") == (
        "File error: The file does not contain the required columns."
    )

    source = pd.DataFrame([{"Label": "Pagamenti dei Premi identificati", "Amount": 12.5}])
    preview = app.preview_table(source, "en")
    assert preview.columns.tolist() == ["Item", "Amount"]
    assert preview.iloc[0].to_dict() == {
        "Item": "Pagamenti dei Premi identificati",
        "Amount": app._fmt(12.5),
    }
    assert app.preview_total_label("T2", "en") == "NOVIS Loyalty Bonus including return"


@pytest.mark.parametrize(
    ("language", "expected_label"),
    [("it", "Imposta di bollo"), ("sk", "Stamp fee"), ("en", "Stamp fee")],
)
def test_stamp_fee_preview_label_is_localized_without_mutating_document_data(language, expected_label):
    source = pd.DataFrame([{"Label": "Imposta di bollo", "Amount": -4.5}])

    preview = app.preview_table(source, language)

    assert preview.iloc[0].to_dict() == {
        app.ui_copy(language)["preview_label"]: expected_label,
        app.ui_copy(language)["preview_amount"]: app._fmt(-4.5),
    }
    assert source.iloc[0].to_dict() == {"Label": "Imposta di bollo", "Amount": -4.5}


def test_italian_docx_template_and_generated_document_copy_are_preserved():
    template = Path(app.TEMPLATE_PATH)
    assert sha256(template.read_bytes()).hexdigest() == EXPECTED_TEMPLATE_SHA256

    tables = {
        "T1": pd.DataFrame([{"Label": "Pagamenti dei Premi identificati", "Amount": 100.0}]),
        "T2": pd.DataFrame([{"Label": "Bonus Fedeltà NOVIS", "Amount": 7.0}]),
        "T3": pd.DataFrame([{"Label": "NOVIS Special Bonus", "Amount": 9.0}]),
    }
    saved = Document(BytesIO(app.doc_to_bytes(app.build_doc(
        "Mario Rossi", "Via Uno 1, Roma", "RSSMRA", "CN-1", "30/06/2025", tables,
    ))))
    text = "\n".join(paragraph.text for paragraph in saved.paragraphs)
    assert "Dettaglio costi per il valore della Sua posizione assicurativa" in text
    assert "Il team NOVIS" in text
    assert saved.tables[0].cell(0, 0).text == "Pagamenti dei Premi identificati"
    assert saved.tables[0].cell(1, 0).text == app.TABLE_CONFIG["T1"]["total_label"]
    assert saved.tables[-1].cell(0, 0).text == (
        "Valore della Sua posizione assicurativa (incluso Bonus Fedeltà NOVIS e NOVIS Special Bonus)"
    )
