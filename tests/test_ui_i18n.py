from hashlib import sha256
from io import BytesIO
from pathlib import Path

import pandas as pd
from docx import Document
from streamlit.testing.v1 import AppTest

import streamlit_app as app


EXPECTED_TEMPLATE_SHA256 = "00fc7245c29a78fee5033f895f8e43aa5503e93c84befee7f69c4f62276b0395"


def test_ui_copy_has_exact_key_parity_and_italian_default():
    assert set(app.UI_COPY) == {"it", "sk"}
    assert set(app.UI_COPY["it"]) == set(app.UI_COPY["sk"])
    assert app.ui_copy("unknown") is app.UI_COPY["it"]
    assert app.ui_copy("it")["page_title"] == "Generatore Lettera Valorizzazione"
    assert app.ui_copy("sk")["page_title"] == "Generátor listu o ocenení"



def test_visible_language_selector_switches_the_initial_screen_to_slovak():
    app_test = AppTest.from_file(str(Path(app.__file__))).run()
    assert app_test.exception == []
    assert app_test.button_group[0].label == "Lingua dell'interfaccia"
    assert app_test.button_group[0].value == "it"

    # Streamlit's test API uses a one-item list for segmented-control state.
    app_test.button_group[0].set_value(["sk"]).run()
    assert app_test.exception == []
    assert app_test.button_group[0].label == "Jazyk rozhrania"
    assert app_test.button_group[0].value == "sk"
    assert [title.value for title in app_test.title] == ["Generátor listu o ocenení"]
    assert [message.value for message in app_test.info] == [
        "Ak chcete pokračovať, nahrajte súbor s pohybmi. Údaje klienta a stiahnutie budú k dispozícii nižšie."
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
    assert app.preview_total_label("T1", "sk") == "Celková suma (bez Bonusu vernosti NOVIS a špeciálneho bonusu)"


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
