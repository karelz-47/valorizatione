# streamlit_insurance_letter.py

# ---- Imports ------------------------------------------------------------
import locale
from datetime import date, timedelta
from io import BytesIO
from pathlib import Path
import re                          
import pandas as pd
import streamlit as st
from babel.numbers import format_currency
from docx import Document            # ← ADD THIS LINE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt   #  ← add Pt
from typing import List

# -------------------------------------------------------------------------
#  LOCALE SETUP
# -------------------------------------------------------------------------
try:
    locale.setlocale(locale.LC_ALL, "it_IT.utf8")
except locale.Error:
    pass  # Streamlit Cloud may lack the locale, but Babel still formats OK

# ╔══════════════════════════════════════════════════════════════════════╗
# ║  HARD‑CODED CONFIGURATION                                            ║
# ╚══════════════════════════════════════════════════════════════════════╝

ITEM_CONFIG = {
    # ────────────────  Table T1  ────────────────
    "Acquisition cost deduction from regular premium": {
        "label": "Costi di emissione e gestione",
        "table": "T1",
        "pos": 1,
    },
    "Contract fee deduction from regular premium": {
        "label": "Costi di emissione e gestione",
        "table": "T1",
        "pos": 1,                 # same position; rows will merge
    },
    "Acquisition cost deduction from single premium": {
        "label": "Costi di emissione e gestione",
        "table": "T1",
        "pos": 1,
    },
    "Contract fee deduction from single premium": {
        "label": "Costi di emissione e gestione",
        "table": "T1",
        "pos": 1,
    },

    "Administrative deduction": {
        "label": "Costi di caricamento",
        "table": "T1",
        "pos": 2,
    },

    "Investment deduction": {
        "label": "Costi di investimento",
        "table": "T1",
        "pos": 3,
    },
    "Investment deduction from Regular Premium Balance": {
        "label": "Costi di investimento",
        "table": "T1",
        "pos": 3,
    },
    "Investment deduction from Single PremiumBalance": {
        "label": "Costi di investimento",
        "table": "T1",
        "pos": 3,
    },

    "Investment return from insurance funds": {
        "label": "Capitalizzazione",
        "table": "T1",
        "pos": 4,
    },

    "Investment return from insurance funds of Regular premium": {
        "label": "Capitalizzazione",
        "table": "T1",
        "pos": 4,
    },

    "Investment return from insurance funds of Single premium": {
        "label": "Capitalizzazione",
        "table": "T1",
        "pos": 4,
    },

    "Paid Premium": {
        "label": "Pagamenti dei Premi identificati",
        "table": "T1",
        "pos": 5,
    },
    
    "Paid Single Premium": {
        "label": "Pagamenti dei Premi identificati",
        "table": "T1",
        "pos": 5,
    },

    "Paid Extra Premium": {
        "label": "Pagamenti dei Premi identificati",
        "table": "T1",
        "pos": 5,
    },
    
    "Returned Premium": {
        "label": "Pagamenti dei Premi identificati",
        "table": "T1",
        "pos": 5,
    },

    "Risk deduction - Death": {
        "label": "Trattenuta copertura rischio morte",
        "table": "T1",
        "pos": 6,
    },
  
    "Risk deduction - accident insurance deduction": {
        "label": "Trattenuta copertura rischio infortunio",
        "table": "T1",
        "pos": 7,
    },
  
    "Risk deduction - Illnesses and operations": {
        "label": "Trattenuta copertura rischio malattia, interventi chirurgici e assistenza",
        "table": "T1",
        "pos": 8,
    },
  
   "Risk deduction - Waiver of premium": {
        "label": "Esonero Pagamento Premi ITP",
        "table": "T1",
        "pos": 9,      # appears after ordered rows
    },
  
    "Partial surrender": {
         "label": "Riscatto (parziale)",
         "table": "T1",
         "pos": 10,
    },
  
    "Partial Surrender Calculated value": {
         "label": "Riscatto (parziale)",
         "table": "T1",
         "pos": 10,
    },

    "Stamp fee": {
         "label": "Imposta di bollo",
         "table": "T1",
         "pos": 11,
    },

    "Stamp Duty Fee": {
         "label": "Imposta di bollo",
         "table": "T1",
         "pos": 11,
    },

    # ────────────────  Table T2  ────────────────
    "Investment return of Novis Loyalty Bonus": {
        "label": "Rendimento Bonus Fedeltà NOVIS",
        "table": "T2",
        "pos": 1,
    },
    "Investment deduction of Novis Loyalty Bonus": {
        "label": "Costi di investimento - Bonus Fedeltà NOVIS",
        "table": "T2",
        "pos": 1,
    },
    # If the raw file already contains the Italian string use it directly:
    "NOVIS Loyalty Bonus": {
        "label": "Bonus Fedeltà NOVIS",
        "table": "T2",
        "pos": 2,
    },
  
    # ────────────────  Table T3 (Special Bonus)  ────────────────
    "NOVIS Special Bonus": {
        "label": "NOVIS Special Bonus",
        "table": "T3",
        "pos": 1,        # only row in its table
    },
   }
 
LABEL_POS = {cfg["label"]: cfg.get("pos", 999) for cfg in ITEM_CONFIG.values()}

POSITIVE_LABELS = {
    "Pagamenti dei Premi identificati",
    "Rendimento Bonus Fedeltà NOVIS",
    "Bonus Fedeltà NOVIS",
    "NOVIS Special Bonus",
}

TABLE_CONFIG = {
    # title empty → no "Item / Importo" header row (as in template)
    "T1": {"title": "", "include_total": True, "total_label": "Somma totale (escluso Bonus Fedeltà NOVIS e Special Bonus)"},
    "T2": {"title": "", "include_total": True, "total_label": "Bonus Fedeltà NOVIS con rendimento"},
    "T3": {"title": "", "include_total": False},
}

LETTER_SUBJECT_TPL = (
    "Dettaglio costi per il valore della Sua posizione assicurativa polizza n. "
    "{contract_number} al {calc_date_str} con codice fiscale {cf}."
)

OUTRO_PARAGRAPH = (
    "Qualora necessitasse di ulteriori informazioni in merito, La invitiamo "
    "gentilmente a riferirsi alla Tabella Costi contenuta nelle Condizioni di Assicurazione.\n\n"
    "Rimaniamo a disposizione per qualsiasi chiarimento e, ringraziando per la "
    "cortese attenzione, Le porgiamo i nostri più cordiali saluti."
)
GOODBYE_LINE = ""
SIGNATURE_BLOCK = (
    "Il team NOVIS"
)
# ── constants (add near the other CONFIG blocks) ──────────────────────
SALUTATION_ADDR = {
    "male": "Egr. Sig.",
    "female": "Gent.ma Sig.ra",
    "company": "Spett.le",
}
SALUTATION_GREET = {
    "male": "Egregio Signor",
    "female": "Gentilissima Signora",
    "company": "Spettabile",
}

COLUMN_ALIASES = {
    "EntryDate": "Item date",
    "ValueDate": "Item date",
    "EntryType": "Item name",
    "Amount": "Item value",
}
EXPECTED_COLS = {"Item date", "Item name", "Item value"}
REQUIRED_CLIENT_FIELDS = ("name", "addr", "cf", "contract")

# UI-only copy. Do not put DOCX text, movement labels, aliases, or calculation
# labels here: those remain Italian source/document data by design.
UI_COPY = {
    "it": {
        "language_selector": "Lingua dell'interfaccia",
        "language_it": "IT",
        "language_sk": "SK",
        "page_title": "Generatore Lettera Valorizzazione",
        "kicker": "Strumento documentale interno",
        "purpose": "Carica i movimenti, verifica i dati cliente e genera la lettera Word.",
        "upload_heading": "Carica i movimenti",
        "upload_helper": "Seleziona un file Excel .xls o .xlsx, massimo 200 MB. Se il pulsante del browser appare in inglese, scegli comunque il file con quel pulsante: il caricamento avviene qui.",
        "upload_caption": "Formati ammessi: .xls e .xlsx · Dimensione massima: 200 MB.",
        "upload_label": "File movimenti *",
        "upload_required": "Per proseguire, carica il file movimenti. I dati cliente e il download saranno disponibili qui sotto.",
        "file_error": "Errore nel file: {error}",
        "missing_columns": "Il file non contiene le colonne richieste.",
        "client_heading": "Dati cliente",
        "client_helper": "I campi contrassegnati con * sono obbligatori. L'importazione dal sistema interno (Apollon) è facoltativa: puoi compilare tutto manualmente.",
        "clipboard_heading": "**Importazione facoltativa dal sistema interno Apollon**",
        "clipboard_label": "Blocca-dati (facoltativo)",
        "import_button": "Importa dati",
        "import_success": "Dati importati: controlla i campi prima di scaricare la lettera.",
        "import_empty": "Incolla prima i dati oppure compila i campi manualmente.",
        "name_label": "Nome e cognome *",
        "address_label": "Indirizzo *",
        "fiscal_code_label": "Codice fiscale *",
        "contract_label": "Numero polizza *",
        "recipient_label": "Destinatario",
        "recipient_male": "Uomo",
        "recipient_female": "Donna",
        "recipient_company": "Società",
        "city_label": "Luogo",
        "date_label": "Data valorizzazione *",
        "date_help": "La data di valorizzazione è sempre l'ultimo giorno del mese.",
        "date_caption": "La data di valorizzazione deve essere l'ultimo giorno del mese.",
        "review_heading": "Verifica e scarica",
        "review_helper": "Controlla l'anteprima prima di generare il documento Word.",
        "preview_heading": "**Anteprima movimenti**",
        "cost_table_heading": "Tabella costi",
        "preview_label": "Label",
        "preview_amount": "Importo",
        "total_t1": "Somma totale (escluso Bonus Fedeltà NOVIS e Special Bonus)",
        "total_t2": "Bonus Fedeltà NOVIS con rendimento",
        "download_button": "Scarica lettera Word",
        "download_required": "Per abilitare il download, completa {missing}.",
        "missing_file": "il file movimenti",
        "missing_client": "i dati cliente obbligatori",
    },
    "sk": {
        "language_selector": "Jazyk rozhrania",
        "language_it": "IT",
        "language_sk": "SK",
        "page_title": "Generátor listu o hodnote zmluvy",
        "kicker": "Interný nástroj na tvorbu dokumentov",
        "purpose": "Nahrajte pohyby, skontrolujte údaje klienta a vytvorte list vo formáte Word.",
        "upload_heading": "Nahrajte pohyby",
        "upload_helper": "Vyberte súbor Excel .xls alebo .xlsx s maximálnou veľkosťou 200 MB. Ak sa tlačidlo prehliadača zobrazí v angličtine, súbor vyberte aj tak týmto tlačidlom: nahranie prebehne tu.",
        "upload_caption": "Povolené formáty: .xls a .xlsx · Maximálna veľkosť: 200 MB.",
        "upload_label": "Súbor s pohybmi (movements) *",
        "upload_required": "Ak chcete pokračovať, nahrajte súbor s pohybmi. Údaje klienta a stiahnutie budú k dispozícii nižšie.",
        "file_error": "Chyba v súbore: {error}",
        "missing_columns": "Súbor neobsahuje požadované stĺpce.",
        "client_heading": "Údaje klienta",
        "client_helper": "Polia označené * sú povinné. Import z interného systému (Apollon) je voliteľný: všetko môžete vyplniť aj ručne.",
        "clipboard_heading": "**Voliteľný import z interného systému Apollon**",
        "clipboard_label": "Blok údajov (voliteľné)",
        "import_button": "Importovať údaje",
        "import_success": "Údaje boli importované: pred stiahnutím listu skontrolujte polia.",
        "import_empty": "Najprv vložte údaje alebo polia vyplňte ručne.",
        "name_label": "Meno a priezvisko *",
        "address_label": "Adresa *",
        "fiscal_code_label": "Daňové identifikačné číslo *",
        "contract_label": "Číslo poistnej zmluvy *",
        "recipient_label": "Adresát",
        "recipient_male": "Muž",
        "recipient_female": "Žena",
        "recipient_company": "Spoločnosť",
        "city_label": "Miesto",
        "date_label": "Dátum ocenenia *",
        "date_help": "Dátum ocenenia je vždy posledný deň v mesiaci.",
        "date_caption": "Dátum ocenenia musí byť posledný deň v mesiaci.",
        "review_heading": "Skontrolujte a stiahnite",
        "review_helper": "Pred vytvorením dokumentu Word skontrolujte náhľad.",
        "preview_heading": "**Náhľad pohybov**",
        "cost_table_heading": "Tabuľka nákladov",
        "preview_label": "Položka",
        "preview_amount": "Suma",
        "total_t1": "Celková suma (bez NOVIS vernostného bonusu a špeciálneho bonusu)",
        "total_t2": "NOVIS vernostný bonus so zhodnotením",
        "download_button": "Stiahnuť list vo formáte Word",
        "download_required": "Ak chcete povoliť stiahnutie, doplňte: {missing}.",
        "missing_file": "súbor s pohybmi",
        "missing_client": "povinné údaje klienta",
    },
    "en": {
        "language_selector": "Interface language",
        "language_it": "IT",
        "language_sk": "SK",
        "page_title": "Valuation Letter Generator",
        "kicker": "Internal document tool",
        "purpose": "Upload transactions, check the client data and generate the Word letter.",
        "upload_heading": "Upload transactions",
        "upload_helper": "Select an Excel .xls or .xlsx file, up to 200 MB. If the browser button appears in English, still choose the file with that button: the upload happens here.",
        "upload_caption": "Accepted formats: .xls and .xlsx · Maximum size: 200 MB.",
        "upload_label": "Movements file *",
        "upload_required": "To continue, upload the transaction file. Client data and the download will be available below.",
        "file_error": "File error: {error}",
        "missing_columns": "The file does not contain the required columns.",
        "client_heading": "Client data",
        "client_helper": "Fields marked with * are required. Importing from the internal system (Apollon) is optional: you can complete everything manually.",
        "clipboard_heading": "**Optional import from the internal system Apollon**",
        "clipboard_label": "Data block (optional)",
        "import_button": "Import data",
        "import_success": "Data imported: check the fields before downloading the letter.",
        "import_empty": "Paste the data first or complete the fields manually.",
        "name_label": "First and last name *",
        "address_label": "Address *",
        "fiscal_code_label": "Tax identification number *",
        "contract_label": "Policy number *",
        "recipient_label": "Recipient",
        "recipient_male": "Man",
        "recipient_female": "Woman",
        "recipient_company": "Company",
        "city_label": "Place",
        "date_label": "Valuation date *",
        "date_help": "The valuation date is always the last day of the month.",
        "date_caption": "The valuation date must be the last day of the month.",
        "review_heading": "Review and download",
        "review_helper": "Check the preview before generating the Word document.",
        "preview_heading": "**Transaction preview**",
        "cost_table_heading": "Cost table",
        "preview_label": "Item",
        "preview_amount": "Amount",
        "total_t1": "Total amount (excluding the NOVIS Loyalty Bonus and Special Bonus)",
        "total_t2": "NOVIS Loyalty Bonus including return",
        "download_button": "Download Word letter",
        "download_required": "To enable the download, complete: {missing}.",
        "missing_file": "the transaction file",
        "missing_client": "the required client data",
    },
}

# Preview-only labels. Source data and generated DOCX labels remain Italian.
PREVIEW_LABEL_OVERRIDES = {
    "sk": {"Imposta di bollo": "Stamp fee"},
    "en": {"Imposta di bollo": "Stamp fee"},
}

PAGE_CSS = """
<style>
    .block-container {max-width: 980px; padding-top: 2.25rem; padding-bottom: 3rem;}
    [data-testid="stHeader"] {background: transparent;}
    .app-kicker {color: #52616b; font-size: 0.85rem; font-weight: 650; letter-spacing: 0.04em; text-transform: uppercase; margin-bottom: 0.35rem;}
    .app-purpose {color: #52616b; margin: 0 0 1.75rem;}
    .section-heading {display: flex; align-items: baseline; gap: 0.65rem; margin-bottom: 0.2rem;}
    .section-number {color: #0f766e; font-size: 0.9rem; font-weight: 700;}
    .section-heading h2 {font-size: 1.25rem; margin: 0;}
    .section-helper {color: #52616b; font-size: 0.92rem; margin: 0 0 1rem;}
    div[data-testid="stDownloadButton"] > button,
    div[data-testid="stButton"] > button[kind="primary"] {min-height: 2.75rem; font-weight: 650;}
    [data-testid="stButtonGroup"] [data-baseweb="button-group"] {max-width: 12rem; margin-bottom: 0.75rem;}
    [data-testid="stButtonGroup"] [data-baseweb="button-group"] > button[data-testid^="stBaseButton-segmented_control"] {min-height: 44px; font-weight: 650;}
    div[data-testid="stDownloadButton"] > button:focus-visible,
    div[data-testid="stButton"] > button[kind="primary"]:focus-visible,
    [data-testid="stButtonGroup"] [data-baseweb="button-group"] > button[data-testid^="stBaseButton-segmented_control"]:focus-visible,
    input:focus-visible, textarea:focus-visible {outline: 3px solid #99f6e4 !important; outline-offset: 2px;}
    @media (max-width: 767px) {
        .block-container {padding: 1.25rem 1rem 2rem;}
        .section-heading h2 {font-size: 1.15rem;}
    }
</style>
"""


def client_fields_complete(name: str, addr: str, cf: str, contract: str) -> bool:
    """Return whether all client values needed for DOCX generation are present."""
    return all([name, addr, cf, contract])


def ui_copy(language: str) -> dict[str, str]:
    """Return the requested UI-only copy, falling back safely to Italian."""
    return UI_COPY.get(language, UI_COPY["it"])


def workflow_missing_requirements(file_loaded: bool, client_complete: bool, language: str = "it") -> list[str]:
    """Provide localized prerequisite status without changing business state."""
    copy = ui_copy(language)
    missing = []
    if not file_loaded:
        missing.append(copy["missing_file"])
    if not client_complete:
        missing.append(copy["missing_client"])
    return missing


def localized_file_error(error: Exception | str, language: str) -> str:
    """Translate known validation text while leaving unexpected diagnostics intact."""
    copy = ui_copy(language)
    detail = str(error)
    if detail == UI_COPY["it"]["missing_columns"]:
        detail = copy["missing_columns"]
    return copy["file_error"].format(error=detail)


def preview_table(table: pd.DataFrame, language: str) -> pd.DataFrame:
    """Create display-only localized preview columns; never mutate DOCX data."""
    copy = ui_copy(language)
    preview_labels = table["Label"].replace(PREVIEW_LABEL_OVERRIDES.get(language, {}))
    # Build the two display columns explicitly: English "Amount" otherwise
    # collides with the source numeric column name before it can be removed.
    return pd.DataFrame(
        {
            copy["preview_label"]: preview_labels,
            copy["preview_amount"]: table["Amount"].apply(_fmt),
        },
        index=table.index,
    )


def preview_total_label(table_id: str, language: str) -> str:
    """Return a display-only translated total heading for the web preview."""
    return ui_copy(language).get(f"total_{table_id.lower()}") or TABLE_CONFIG[table_id]["total_label"]


def render_section_heading(number: int, title: str, helper: str) -> None:
    st.markdown(
        f'<div class="section-heading"><span class="section-number">{number:02d}</span><h2>{title}</h2></div>',
        unsafe_allow_html=True,
    )
    st.markdown(f'<p class="section-helper">{helper}</p>', unsafe_allow_html=True)

# -------------------------------------------------------------------------
#  HELPERS
# -------------------------------------------------------------------------

def _fmt(amount: float) -> str:
    return format_currency(amount, "EUR", locale="it_IT")

def last_day_prev_month(d: date) -> date:
    """Return the last calendar day of the month preceding *d*."""
    return d.replace(day=1) - timedelta(days=1)

def last_name(name: str) -> str:
    """Return the surname; keep prefixes like 'Di', 'De', 'Del', etc."""
    tokens = name.split()
    if len(tokens) >= 2 and tokens[-2].lower() in {
        "di", "de", "del", "della", "d'", "da", "van", "von", "la", "le", "Di", "De", "Del", "Della", "D'", "Da", "Van", "Von", "La", "Le"
    }:
        return " ".join(tokens[-2:])           # 'Di Salvatore'
    return tokens[-1]                          # default: last token only

def make_intro(recipient_type: str, client_name: str, calc_date: str) -> str:
    """
    Builds the greeting + first paragraph in one shot, e.g.
    'Egregio Signor Rossi,\nsiamo con la presente … al 30/06/2025.'
    """
    if recipient_type == "company":
        greet_name = client_name
    else:
        greet_name = last_name(client_name)           # keeps 'Di Salvatore'

    greeting = f"{SALUTATION_GREET[recipient_type]} {greet_name},"
    body = (
        "siamo con la presente a trasmetterLe di seguito la tabella riportante il "
        "dettaglio dei costi applicati ai fini di calcolo del valore della Sua "
        f"posizione assicurativa al {calc_date}."
    )
    return f"{greeting}\n{body}"


def standardise_columns(df: pd.DataFrame) -> pd.DataFrame:
    if EXPECTED_COLS.issubset(df.columns):
        return df
    df = df.rename(columns={k: v for k, v in COLUMN_ALIASES.items() if k in df.columns})
    if not EXPECTED_COLS.issubset(df.columns):
        raise ValueError("Il file non contiene le colonne richieste.")
    return df


def aggregate_tables(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    df["Item value"] = pd.to_numeric(df["Item value"], errors="coerce")
    df = df.dropna(subset=["Item value"])
    df["Label"] = df["Item name"].apply(lambda x: ITEM_CONFIG.get(x, {}).get("label", x))
    df["Table"] = df["Item name"].apply(lambda x: ITEM_CONFIG.get(x, {}).get("table", "T1"))
    # invert sign for every label NOT in POSITIVE_LABELS (except we keep actual sign
    # for 'Capitalizzazione')
    df["Signed"] = df.apply(
      lambda r: r["Item value"]
      if r["Label"] in POSITIVE_LABELS or r["Label"] == "Capitalizzazione"
      else -r["Item value"],
      axis=1,
    )

    # create the grouped dataframe _before_ the loop
    grouped = (
        df.groupby(["Table", "Label"], as_index=False)["Signed"].sum()
        .rename(columns={"Signed": "Amount"})
    )
    grouped = grouped[grouped["Amount"] != 0]   # ← hide rows that net to €0

    tables = {}
    for tid, g in grouped.groupby("Table"):
      g["sort_key"] = g["Label"].apply(lambda x: LABEL_POS.get(x, 999))
      g = g.sort_values(["sort_key", "Label"]).drop(columns="sort_key")
      tables[tid] = g.drop(columns="Table")
    return tables

def doc_to_bytes(doc: Document) -> bytes:
    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()

def _safe_style(paragraph, style_name: str):
    """Apply Word style only if it exists in the template."""
    try:
        paragraph.style = style_name
    except KeyError:
        # template lacks the style – skip silently
        pass

def _safe_table_style(table, style_name: str) -> bool:
    try:
        table.style = style_name
        return True
    except KeyError:
        return False

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

def _add_thin_borders(tbl):
    """Ensure 0.5-pt black borders if the table style has none."""
    tbl_pr = tbl._tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        elem = borders.find(qn(f"w:{edge}"))
        if elem is None:
            elem = OxmlElement(f"w:{edge}")
            borders.append(elem)
        elem.set(qn("w:val"), "single")
        elem.set(qn("w:sz"), "4")     # 0.5 pt
        elem.set(qn("w:color"), "000000")

def parse_clipboard(blob: str) -> dict:
    """
    Extract contract, name, address, fiscal code from the pasted block.
    Returns {"contract": …, "name": …, "addr": …, "cf": …}
    Missing fields come back empty.
    """
    patterns = {
        "contract": r"Contract number:\s*(.+)",
        "name":     r"Policyholder:\s*(.+)",
        "addr":     r"Permanent residence:\s*(.+)",
        "cf":       r"Personal number:\s*(.+)",
    }
    out = {k: "" for k in patterns}
    for key, pat in patterns.items():
        m = re.search(pat, blob, flags=re.I)
        if m:
            out[key] = m.group(1).strip()
    return out

def split_addr(addr: str) -> list[str]:
    """
    Turn  'Street 8, 23849 Rogeno, Italy'
    into ['Street 8', '23849 Rogeno', 'Italy'].
    """
    return [p.strip() for p in addr.split(",") if p.strip()]


# -------------------------------------------------------------------------
#  DOCX BUILDER
# -------------------------------------------------------------------------

TEMPLATE_PATH = Path(__file__).resolve().parent / "Novis_hl_papier_IT_motyl_12072023_prev.docx"


def build_doc(
    client_name: str,
    client_addr: str,
    cf: str,
    contract: str,
    calc_date: str,
    tables: dict[str, pd.DataFrame],
    recipient_type: str = "male",
    city: str = "Bratislava",
) -> Document:
    
    doc = Document(TEMPLATE_PATH)
    doc.styles["Normal"].font.size = Pt(11)

    # address block
    prefix_short = SALUTATION_ADDR[recipient_type]
    p = doc.add_paragraph(f"{prefix_short} {client_name}")
    p.paragraph_format.left_indent = Inches(4)

    for line in split_addr(client_addr):
        q = doc.add_paragraph(line)
        q.paragraph_format.left_indent = Inches(4)

    today_str = date.today().strftime("%d/%m/%Y")
    r = doc.add_paragraph(f"{city}, {today_str}")
    doc.add_paragraph("")   # blank
    
    # 2-line replacement for the subject block
    p = doc.add_paragraph()
    _safe_style(p, "Heading 2")
    p.add_run("Dettaglio costi per il valore della Sua posizione assicurativa polizza n. ").bold = True
    p.add_run(contract).bold = True              # policy number
    p.add_run(f" al {calc_date} con codice fiscale ").bold = True
    p.add_run(cf).bold = True                    # codice fiscale
    
    doc.add_paragraph("")  # blank line after subject
    
    intro_text = make_intro(recipient_type, client_name, calc_date)
    para = doc.add_paragraph(intro_text)
    para.alignment = WD_ALIGN_PARAGRAPH.LEFT      # greeting left-aligned
    doc.add_paragraph("")  # blank line after intro

    grand_total = 0
  
    # tables in predefined order
    for tid in [k for k in TABLE_CONFIG if k in tables]:
        cfg = TABLE_CONFIG[tid]
        df_tbl = tables[tid]

        if cfg["title"]:
            _safe_style(
                doc.add_paragraph(cfg["title"]),
                "Heading 3",
            )
      
        header = bool(cfg["title"])
        rows = 1 if header else 0
        tbl = doc.add_table(rows=rows, cols=2)   # create table
        if not _safe_table_style(tbl, "Table Grid"):
          _add_thin_borders(tbl)      # fallback when style is absent
          if header:
                  tbl.rows[0].cells[0].text = "Item"
                  hdr_imp = tbl.rows[0].cells[1]
                  hdr_imp.text = "Importo"
                  hdr_imp.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

        for _, row in df_tbl.iterrows():
            c1, c2 = tbl.add_row().cells
            c1.text = row["Label"]
            # bold the Special Bonus row
            if row["Label"] == "NOVIS Special Bonus":
               for run in c1.paragraphs[0].runs + c2.paragraphs[0].runs:
                    run.bold = True
            c2.text = _fmt(row["Amount"])
            c2.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

        subtotal = df_tbl["Amount"].sum()
        if cfg.get("include_total"):
            c1, c2 = tbl.add_row().cells
            c1.text = cfg.get("total_label", "Totale")
            for r in c1.paragraphs[0].runs:
                r.bold = True
            c2.text = _fmt(subtotal)
            c2.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
            c2.paragraphs[0].runs[0].bold = True

        grand_total += subtotal
        doc.add_paragraph("")

    # grand-total as its own table
    gt = doc.add_table(rows=1, cols=2)
    _safe_table_style(gt, "Table Grid") or _add_thin_borders(gt)

    c1, c2 = gt.rows[0].cells
    c1.text = "Valore della Sua posizione assicurativa (incluso Bonus Fedeltà NOVIS e NOVIS Special Bonus)"
    c2.text = _fmt(grand_total)
    c2.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

    # bold label + amount
    for run in c1.paragraphs[0].runs:
      run.bold = True
    c2.paragraphs[0].runs[0].bold = True

    doc.add_paragraph("")           # spacer
    doc.add_paragraph(OUTRO_PARAGRAPH)
    doc.add_paragraph("")
    doc.add_paragraph(SIGNATURE_BLOCK)
    doc.add_paragraph("")                 # empty line after "Il team NOVIS"
    doc.add_paragraph(
    "NOVIS Insurance Company,\n"
    "NOVIS Versicherungsgesellschaft,\n"
    "NOVIS Compagnia di Assicurazioni,\n"
    "NOVIS Poisťovňa a.s."
    )
    return doc

# -------------------------------------------------------------------------
#  STREAMLIT FRONT END
# -------------------------------------------------------------------------

def main():
    # Read the persisted choice before page config so the browser title follows it.
    initial_language = st.session_state.get("ui_language", "it")
    st.set_page_config(page_title=ui_copy(initial_language)["page_title"], layout="centered")
    st.markdown(PAGE_CSS, unsafe_allow_html=True)

    language = st.segmented_control(
        ui_copy(initial_language)["language_selector"],
        options=("it", "sk", "en"),
        default=initial_language,
        format_func=str.upper,
        key="ui_language",
        selection_mode="single",
    ) or "it"
    copy = ui_copy(language)

    st.markdown(f'<div class="app-kicker">{copy["kicker"]}</div>', unsafe_allow_html=True)
    st.title(copy["page_title"])
    st.markdown(f'<p class="app-purpose">{copy["purpose"]}</p>', unsafe_allow_html=True)

    with st.container(border=True):
        render_section_heading(1, copy["upload_heading"], copy["upload_helper"])
        st.caption(copy["upload_caption"])
        file = st.file_uploader(copy["upload_label"], type=["xls", "xlsx"])

    if file is None:
        st.info(copy["upload_required"])
        return

    try:
        df = standardise_columns(pd.read_excel(file))
    except Exception as error:
        st.error(localized_file_error(error, language))
        return

    tables = aggregate_tables(df)
    with st.container(border=True):
        render_section_heading(2, copy["client_heading"], copy["client_helper"])
        st.markdown(copy["clipboard_heading"])
        clip_txt = st.text_area(copy["clipboard_label"], height=140, key="clip")
        if st.button(copy["import_button"], type="secondary"):
            if clip_txt.strip():
                parsed = parse_clipboard(clip_txt)
                parsed["addr"] = "\n".join(split_addr(parsed["addr"]))
                st.session_state.update(
                    contract=parsed["contract"],
                    name=parsed["name"],
                    addr=parsed["addr"],
                    cf=parsed["cf"],
                )
                st.success(copy["import_success"])
            else:
                st.info(copy["import_empty"])

        name = st.text_input(copy["name_label"], key="name")
        addr = st.text_area(copy["address_label"], key="addr")
        cf = st.text_input(copy["fiscal_code_label"], key="cf")
        contract = st.text_input(copy["contract_label"], key="contract")

        recipient_col, city_col, date_col = st.columns(3)
        with recipient_col:
            label2value = {
                copy["recipient_male"]: "male",
                copy["recipient_female"]: "female",
                copy["recipient_company"]: "company",
            }
            recip_label = st.selectbox(copy["recipient_label"], list(label2value.keys()))
            recipient_type = label2value[recip_label]
        with city_col:
            city = st.text_input(copy["city_label"], "Bratislava")
        with date_col:
            today = date.today()
            opts = []
            selected_date = last_day_prev_month(today)
            for _ in range(12):
                opts.append(selected_date)
                selected_date = last_day_prev_month(selected_date)
            calc_date = st.selectbox(
                copy["date_label"],
                opts,
                index=0,
                format_func=lambda value: value.strftime("%d/%m/%Y"),
                help=copy["date_help"],
            )
        st.caption(copy["date_caption"])

    client_complete = client_fields_complete(name, addr, cf, contract)
    with st.container(border=True):
        render_section_heading(3, copy["review_heading"], copy["review_helper"])
        st.markdown(copy["preview_heading"])
        for tid in [key for key in TABLE_CONFIG if key in tables]:
            table = tables[tid]
            cfg = TABLE_CONFIG[tid]
            st.markdown(f"#### {cfg['title'] or copy['cost_table_heading']}")
            st.dataframe(preview_table(table, language), use_container_width=True)
            if cfg.get("include_total"):
                st.markdown(f"**{preview_total_label(tid, language)}: {_fmt(table['Amount'].sum())}**")

        if client_complete:
            calc_date_str = calc_date.strftime("%d/%m/%Y")
            doc = build_doc(
                name, addr, cf, contract, calc_date_str, tables,
                recipient_type=recipient_type,
                city=city,
            )
            st.download_button(
                label=copy["download_button"],
                data=doc_to_bytes(doc),
                file_name=f"VAL_{contract}_{date.today().strftime('%d%m%y')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary",
            )
        else:
            missing = ", ".join(workflow_missing_requirements(True, client_complete, language))
            st.info(copy["download_required"].format(missing=missing))


if __name__ == "__main__":
    main()
