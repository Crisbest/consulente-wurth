import csv
import os
import re
import zipfile
import xml.etree.ElementTree as ET
import streamlit as st
from google import genai
from google.genai import types

# ==============================================================================
# CONFIGURAZIONE PAGINA
# ==============================================================================
st.set_page_config(
    page_title="Consulente Tecnico Adesivi & Sigillanti Würth",
    page_icon="🔴",
    layout="wide"
)

# ==============================================================================
# LETTURA FILE .XLSX SENZA PANDAS / NUMPY (TRAMITE ZIP + XML)
# ==============================================================================
def read_xlsx_rows(xlsx_path: str) -> list[dict]:
    ns = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(xlsx_path, "r") as z:
        shared_strings = []
        if "xl/sharedStrings.xml" in z.namelist():
            ss_root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in ss_root.findall("main:si", ns):
                text_parts = [t.text or "" for t in si.findall(".//main:t", ns)]
                shared_strings.append("".join(text_parts))

        sheet_root = ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
        rows_data = []
        for row_elem in sheet_root.findall(".//main:sheetData/main:row", ns):
            row_vals = {}
            for c in row_elem.findall("main:c", ns):
                ref = c.attrib.get("r", "")
                col_letters = "".join(ch for ch in ref if ch.isalpha())
                cell_type = c.attrib.get("t", "")
                v_elem = c.find("main:v", ns)
                is_elem = c.find("main:is", ns)
                val = ""
                if cell_type == "s" and v_elem is not None and v_elem.text is not None:
                    idx = int(v_elem.text)
                    val = shared_strings[idx] if idx < len(shared_strings) else ""
                elif cell_type == "inlineStr" and is_elem is not None:
                    val = "".join(t.text or "" for t in is_elem.findall(".//main:t", ns))
                elif v_elem is not None and v_elem.text is not None:
                    val = v_elem.text
                row_vals[col_letters] = val
            rows_data.append(row_vals)

    if not rows_data:
        return []

    def col_to_index(col_str: str) -> int:
        num = 0
        for ch in col_str:
            num = num * 26 + (ord(ch.upper()) - ord("A") + 1)
        return num

    ordered_cols = sorted(
        {k for r in rows_data for k in r.keys()},
        key=col_to_index
    )
    header_map = {col: (rows_data[0].get(col, "").strip() or f"Col_{col}") for col in ordered_cols}

    records = []
    for r in rows_data[1:]:
        item = {}
        for col in ordered_cols:
            item[header_map[col]] = r.get(col, "")
        if any(str(v).strip() for v in item.values()):
            records.append(item)
    return records

def trova_file_catalogo() -> tuple[str, str]:
    for name in ["Adesivi_Wurth.csv", "Adesivi Wurth.csv"]:
        if os.path.exists(name):
            return name, "csv"
    for name in ["Adesivi Wurth.xlsx", "Adesivi_Wurth.xlsx", "Adesivi Wurth"]:
        if os.path.exists(name):
            return name, "xlsx"
    for fname in os.listdir("."):
        low = fname.lower()
        if "wurth" in low or "adesiv" in low:
            if low.endswith(".csv"):
                return fname, "csv"
            if low.endswith(".xlsx"):
                return fname, "xlsx"
    return "", ""

# ==============================================================================
# 1. CARICAMENTO E PULIZIA DATASET WÜRTH (SENZA PANDAS / NUMPY)
# ==============================================================================
@st.cache_data
def load_catalog() -> list[dict]:
    path, kind = trova_file_catalogo()
    if not path:
        raise FileNotFoundError(
            "Non trovo il file del catalogo nella cartella corrente. "
            "Assicurati che 'Adesivi Wurth' (.xlsx) o 'Adesivi_Wurth.csv' sia nella stessa cartella dello script."
        )

    if kind == "csv":
        with open(path, mode="r", encoding="utf-8-sig", newline="") as f:
            raw_records = list(csv.DictReader(f))
    else:
        raw_records = read_xlsx_rows(path)

    records = []
    for raw_row in raw_records:
        row = {}
        for k, v in raw_row.items():
            val = "" if v is None else str(v)
            val = re.sub(r"\[cite:.*?\]", "", val).strip()
            row[k] = val if val else "N.D."

        colore_raw = row.get("Colore", "N.D.")
        if not colore_raw or colore_raw == "N.D.":
            lista_colori = []
        else:
            lista_colori = [
                c.strip() for c in colore_raw.split(";")
                if c.strip() and c.strip() != "N.D."
            ]
        row["Lista_Colori"] = lista_colori
        records.append(row)
    return records

catalog = load_catalog()

ALL_COLORS = sorted({c for item in catalog for c in item["Lista_Colori"]})
ALL_TYPES = sorted({item.get("Tipologia", "N.D.") for item in catalog if item.get("Tipologia", "N.D.") != "N.D."})

# ==============================================================================
# 2. FUNZIONE DI RICERCA SUL CATALOGO (USATA DALL'AI TRAMITE TOOL CALLING)
# ==============================================================================
def estrai_numero_shore(val_str: str) -> float | None:
    if not val_str or val_str == "N.D.":
        return None
    m = re.search(r"(\d+(?:[.,]\d+)?)", str(val_str))
    if m:
        return float(m.group(1).replace(",", "."))
    return None

def cerca_prodotti_wurth(
    materiale_1: str = "",
    materiale_2: str = "",
    colore: str = "",
    tipologia: str = "",
    ambiente: str = "",
    parole_chiave: str = "",
    shore_minimo: float = 0.0,
    shore_massimo: float = 0.0
) -> list[dict]:
    """
    Cerca nel catalogo Würth filtrando per materiali compatibili,
    colore, tipologia, ambiente, parole chiave tecniche (cercate su tutti i campi)
    e intervallo numerico di Durezza Shore (shore_minimo / shore_massimo).
    """
    res = list(catalog)

    if materiale_1:
        m1 = materiale_1.lower().strip()
        res = [
            r for r in res
            if m1 in r.get("Materiali Compatibili", "").lower()
            or m1 in r.get("Combinazioni Materiali Ricerca", "").lower()
        ]

    if materiale_2:
        m2 = materiale_2.lower().strip()
        res = [
            r for r in res
            if m2 in r.get("Materiali Compatibili 2", "").lower()
            or m2 in r.get("Combinazioni Materiali Ricerca", "").lower()
        ]

    if colore:
        col = colore.lower().strip()
        if "ral" in col:
            res = [r for r in res if "ral" in r.get("Colore", "").lower()]
        else:
            res = [
                r for r in res
                if col in r.get("Colore", "").lower()
                or col in r.get("Codici Articolo e Colore", "").lower()
            ]

    if tipologia:
        tip = tipologia.lower().strip()
        res = [r for r in res if tip in r.get("Tipologia", "").lower()]

    if ambiente:
        amb = ambiente.lower().strip()
        res = [r for r in res if amb in r.get("Ambiente di utilizzo", "").lower()]

    if shore_minimo and shore_minimo > 0:
        filtered_shore = []
        for r in res:
            val_s = estrai_numero_shore(r.get("Durezza Shore", ""))
            if val_s is not None and val_s >= shore_minimo:
                filtered_shore.append(r)
        res = filtered_shore

    if shore_massimo and shore_massimo > 0:
        filtered_shore = []
        for r in res:
            val_s = estrai_numero_shore(r.get("Durezza Shore", ""))
            if val_s is not None and val_s <= shore_massimo:
                filtered_shore.append(r)
        res = filtered_shore

    if parole_chiave:
        tokens = [t.strip().lower() for t in re.split(r"[\s,;]+", parole_chiave) if len(t.strip()) >= 2]
        for tok in tokens:
            res = [
                r for r in res
                if tok in " ".join(str(v) for v in r.values()).lower()
            ]

    risultati = []
    for row in res[:30]:
        risultati.append({
            "nome_prodotto": row.get("Nome Prodotto", "N.D."),
            "tipologia": row.get("Tipologia", "N.D."),
            "natura_chimica": row.get("Natura Chimica", "N.D."),
            "codici_e_colori": row.get("Codici Articolo e Colore", "N.D."),
            "colori_disponibili": row.get("Colore", "N.D."),
            "materiali_compatibili": row.get("Materiali Compatibili", "N.D."),
            "ambiente": row.get("Ambiente di utilizzo", "N.D."),
            "durezza_shore": f"{row.get('Durezza Shore', 'N.D.')} ({row.get('Fascia Shore', 'N.D.')})",
            "caratteristiche_speciali": row.get("Caratteristiche Speciali", "N.D."),
            "vantaggi_chiave": row.get("Vantaggi Chiave", "N.D."),
            "limitazioni_uso": row.get("Limitazioni d'uso", "N.D."),
            "link_catalogo": row.get("Link Catalogo", "N.D.")
        })

    return risultati

# ==============================================================================
# 3. SYSTEM PROMPT E CHIAMATA ALL'INTELLIGENZA ARTIFICIALE (GEMINI)
# ==============================================================================
SYSTEM_INSTRUCTION = """
Sei l'assistente tecnico specializzato esclusivamente in adesivi, sigillanti e nastri Würth.
Hai accesso al database completo di prodotti Würth tramite lo strumento `cerca_prodotti_wurth`.

REGOLE OBBLIGATORIE:
1. Usa SEMPRE lo strumento `cerca_prodotti_wurth` prima di rispondere:
   - Se l'utente cerca una sigla o parola nel nome (es. 'STP', 'K+D', 'MS', 'HT', 'Hybrid'), passala in `parole_chiave` senza restringere troppo gli altri filtri.
   - Se l'utente chiede una durezza Shore minima o massima (es. "Shore superiore a 70"), usa `shore_minimo=70` (e lascia `tipologia=""` se non espressamente richiesto, perché molti adesivi nel catalogo sono classificati come 'Adesivo Sigillante' o 'Sigillante'!).
   - Se una ricerca restituisce 0 o pochi risultati, riprova allargando i parametri (togliendo `tipologia` o `parole_chiave`).
2. Consiglia ESCLUSIVAMENTE i prodotti restituiti dal database Würth, elencando TUTTI i prodotti pertinenti trovati (non fermarti a uno solo se ce ne sono altri!).
3. Per ogni prodotto consigliato indica chiaramente:
   - **Nome Prodotto** e **Tipologia / Natura Chimica**
   - **Durezza Shore** (se presente)
   - **Codici Articolo e Colori** (evidenziando il codice esatto per il colore richiesto dall'utente, se presente)
   - **Perché è adatto** (vantaggi chiave, ambiente interno/esterno, eventuali certificazioni)
   - **Avvertenze e Limitazioni d'uso** (fondamentale: segnala sempre se serve primer, limiti di temperatura o materiali incompatibili come PE, PP, PTFE)
   - **Link al catalogo**
"""

def chiedi_all_ai(domanda_utente: str, api_key: str, modello_ai: str = "gemini-3.5-flash-lite") -> str:
    client = genai.Client(api_key=api_key)
    response = client.models.generate_content(
        model=modello_ai,
        contents=domanda_utente,
        config=types.GenerateContentConfig(
            system_instruction=SYSTEM_INSTRUCTION,
            tools=[cerca_prodotti_wurth],
            temperature=0.2,
        ),
    )
    return response.text

# ==============================================================================
# 4. INTERFACCIA WEB (STREAMLIT)
# ==============================================================================
st.title("🔴 Consulente AI Adesivi & Sigillanti Würth")
st.caption(f"Catalogo caricato: **{len(catalog)} prodotti** | Ricerca intelligente per incollaggio, sigillatura e colore")

with st.sidebar:
    st.header("⚙️ Configurazione AI")
    default_key = os.environ.get("GEMINI_API_KEY", "")
    if not default_key:
        try:
            default_key = st.secrets.get("GEMINI_API_KEY", "")
        except Exception:
            default_key = ""

    api_key = st.text_input(
        "Gemini API Key",
        type="password",
        value=default_key,
        help="Puoi impostarla tramite variabile d'ambiente GEMINI_API_KEY, .streamlit/secrets.toml oppure incollarla qui"
    )
    modello_ai = st.selectbox(
        "Modello Gemini",
        ["gemini-3.5-flash-lite", "gemini-2.5-flash"],
        index=0
    )
    st.divider()
    st.header("🎨 Ricerca Rapida per Colore")
    colore_scelto = st.selectbox("Seleziona un colore dal catalogo:", ["Tutti"] + ALL_COLORS)
    tipo_scelto = st.selectbox("Filtra per tipologia:", ["Tutte"] + ALL_TYPES)

tab_ai, tab_colore = st.tabs(["🤖 Assistente AI Incollaggio & Sigillatura", "🎨 Esplora per Colore"])

with tab_ai:
    st.markdown("Descrivi cosa devi incollare o sigillare, i materiali, l'ambiente (interno/esterno) o il colore desiderato.")

    esempi = [
        "Devo incollare alluminio e vetro all'esterno, mi serve un prodotto grigio.",
        "Cerco tutti i siliconi o sigillanti disponibili nel colore Testa di Moro o Marrone.",
        "Quale prodotto Würth posso usare per sigillare in ambito alimentare (certificato ISEGA)?",
        "Devo incollare EPDM su calcestruzzo all'esterno."
    ]
    cols = st.columns(2)
    for idx, es in enumerate(esempi):
        if cols[idx % 2].button(f"💡 {es}", use_container_width=True):
            st.session_state["query_ai"] = es

    query = st.text_area(
        "La tua richiesta tecnica:",
        value=st.session_state.get("query_ai", ""),
        height=100,
        placeholder="Es: Devo incollare lamiera zincata su legno all'esterno, verniciabile..."
    )

    if st.button("Cerca soluzione Würth", type="primary"):
        if not api_key:
            st.error("Inserisci la Gemini API Key nella barra laterale per avviare l'assistente AI.")
        elif not query.strip():
            st.warning("Scrivi prima una domanda o seleziona uno degli esempi.")
        else:
            with st.spinner("Analisi compatibilità materiali e ricerca nel catalogo Würth..."):
                try:
                    risposta = chiedi_all_ai(query, api_key, modello_ai)
                    st.session_state["ultima_risposta_ai"] = risposta
                except Exception as e:
                    st.error(f"Errore durante la chiamata AI: {e}")

    if st.session_state.get("ultima_risposta_ai"):
        st.divider()
        st.markdown(st.session_state["ultima_risposta_ai"])

with tab_colore:
    st.subheader("Filtro diretto per Colore e Tipologia")
    filtrati = list(catalog)

    if colore_scelto != "Tutti":
        filtrati = [r for r in filtrati if colore_scelto in r["Lista_Colori"]]
    if tipo_scelto != "Tutte":
        filtrati = [r for r in filtrati if r.get("Tipologia") == tipo_scelto]

    st.write(f"**{len(filtrati)} prodotti trovati**")
    for row in filtrati:
        with st.expander(f"**{row['Nome Prodotto']}** — {row['Tipologia']} | Colori: {row['Colore']}"):
            st.markdown(f"**Natura Chimica:** {row['Natura Chimica']}")
            st.markdown(f"**Codici Articolo e Colore:**\n```text\n{row['Codici Articolo e Colore']}\n```")
            st.markdown(f"**Materiali Compatibili:** {row['Materiali Compatibili']}")
            st.markdown(f"**Ambiente:** {row['Ambiente di utilizzo']} | **Durezza Shore:** {row['Durezza Shore']}")
            st.markdown(f"**Vantaggi:** {row['Vantaggi Chiave']}")
            lim_uso = row["Limitazioni d'uso"]
            st.warning(f"**Limitazioni d'uso:** {lim_uso}")
            if row["Link Catalogo"] != "N.D.":
                st.markdown(f"[Apri nel catalogo Würth]({row['Link Catalogo']})")
