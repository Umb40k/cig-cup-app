"""
App Streamlit per l'arricchimento di un elenco di CIG con i dati
disponibili dall'API pubblica di ANAC (getSmartCig): CUP, stazione
appaltante, CPV, date di pubblicazione.

Avvio:
    pip install -r requirements.txt
    streamlit run app_cig_cup.py
"""

import time
from io import BytesIO
from concurrent.futures import ThreadPoolExecutor, as_completed

import pandas as pd
import requests
import streamlit as st
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------
# Configurazione
# --------------------------------------------------------------------------

API_BASE = "https://api.anticorruzione.it/apicig/1.0.0/getSmartCig/"
RICHIESTA_TIMEOUT = 20
PAUSA_TRA_RICHIESTE = 0.0
MAX_TENTATIVI = 3
MAX_WORKER_THREADS = 10  # chiamate all'API in parallelo

COLONNE_RISULTATO = [
    "CIG",
    "Codice risposta",
    "CUP",
    "Stazione Appaltante",
    "Citta",
    "Regione",
    "Codice AUSA",
    "Data pubblicazione bando",
    "Data creazione CIG",
    "CPV",
]

COLORE_PRIMARIO = "#0B3D62"
COLORE_SECONDARIO = "#EEF3F8"
COLORE_OK = "#1E7A46"
COLORE_ERRORE = "#B3261E"

st.set_page_config(
    page_title="Recupero CUP da CIG — ANAC",
    page_icon="📋",
    layout="wide",
)

# --------------------------------------------------------------------------
# Stile
# --------------------------------------------------------------------------

st.markdown(
    f"""
    <style>
    .main {{
        background-color: #FAFBFC;
    }}
    .app-header {{
        background-color: {COLORE_PRIMARIO};
        padding: 1.6rem 2rem;
        border-radius: 8px;
        margin-bottom: 1.5rem;
    }}
    .app-header h1 {{
        color: white;
        font-size: 1.5rem;
        margin: 0;
        font-weight: 600;
    }}
    .app-header p {{
        color: #D6E2EE;
        margin: 0.3rem 0 0 0;
        font-size: 0.95rem;
    }}
    .info-box {{
        background-color: {COLORE_SECONDARIO};
        border-left: 4px solid {COLORE_PRIMARIO};
        padding: 0.9rem 1.2rem;
        border-radius: 4px;
        margin-bottom: 1rem;
        font-size: 0.9rem;
    }}
    div[data-testid="stMetricValue"] {{
        font-size: 1.6rem;
        color: {COLORE_PRIMARIO};
    }}
    .stButton > button {{
        background-color: {COLORE_PRIMARIO};
        color: white;
        border-radius: 6px;
        padding: 0.5rem 1.5rem;
        border: none;
        font-weight: 600;
    }}
    .stButton > button:hover {{
        background-color: #0A3352;
        color: white;
    }}
    footer {{visibility: hidden;}}
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="app-header">
        <h1>Recupero CUP e dati collegati ai CIG</h1>
        <p>Interrogazione automatica dell'API pubblica ANAC (getSmartCig) a partire da un elenco di CIG</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# --------------------------------------------------------------------------
# Funzioni
# --------------------------------------------------------------------------


def interroga_cig(cig: str) -> dict:
    import random

    url = API_BASE + cig
    ultimo_errore = None
    for tentativo in range(1, MAX_TENTATIVI + 1):
        try:
            resp = requests.get(url, timeout=RICHIESTA_TIMEOUT)
            # 5xx: errore lato server ANAC, spesso transitorio -> ha senso ritentare
            if resp.status_code >= 500:
                ultimo_errore = f"{resp.status_code} Server Error"
                attesa = min(2 ** tentativo, 6) + random.uniform(0, 0.5)
                time.sleep(attesa)
                continue
            resp.raise_for_status()
            return resp.json()
        except Exception as e:
            ultimo_errore = e
            attesa = min(2 ** tentativo, 6) + random.uniform(0, 0.5)
            time.sleep(attesa)
    return {"errore": str(ultimo_errore)}


def estrai_dati(cig: str, risposta: dict) -> dict:
    riga = {
        "CIG": cig,
        "Codice risposta": risposta.get("codice_risposta", ""),
        "CUP": "",
        "Stazione Appaltante": "",
        "Citta": "",
        "Regione": "",
        "Codice AUSA": "",
        "Data pubblicazione bando": "",
        "Data creazione CIG": "",
        "CPV": "",
    }

    if "errore" in risposta:
        riga["Codice risposta"] = f"ERRORE RETE: {risposta['errore']}"
        return riga

    bando = risposta.get("bando") or {}
    cup_list = bando.get("CUP") or []
    riga["CUP"] = "; ".join(c.get("CUP", "") for c in cup_list if c.get("CUP"))

    cpv_list = bando.get("CPV") or []
    cpv_desc = []
    for c in cpv_list:
        cod = c.get("COD_CPV", "")
        desc = c.get("DESCRIZIONE_CPV", "")
        if cod or desc:
            cpv_desc.append(f"{cod} - {desc}")
    riga["CPV"] = "; ".join(cpv_desc)

    sa = risposta.get("stazione_appaltante") or {}
    riga["Stazione Appaltante"] = sa.get("DENOMINAZIONE_AMMINISTRAZIONE_APPALTANTE", "")
    riga["Citta"] = sa.get("CITTA", "")
    riga["Regione"] = sa.get("REGIONE", "")
    riga["Codice AUSA"] = sa.get("CODICE_AUSA", "")

    pub = risposta.get("pubblicazioni") or {}
    riga["Data pubblicazione bando"] = pub.get("DATA_PUBBLICAZIONE", "")
    riga["Data creazione CIG"] = pub.get("DATA_CREAZIONE", "")

    return riga


def leggi_cig_da_excel(file) -> list:
    """Legge i CIG dal file caricato. Cerca la prima colonna il cui
    intestazione contiene 'CIG', sul primo foglio disponibile."""
    wb = openpyxl.load_workbook(file, data_only=True)
    ws = wb[wb.sheetnames[0]]

    intestazioni = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    colonna_cig = None
    for idx, val in enumerate(intestazioni, start=1):
        if val and "CIG" in str(val).upper():
            colonna_cig = idx
            break
    if colonna_cig is None:
        colonna_cig = 1  # fallback: prima colonna

    cig_list = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        val = row[colonna_cig - 1]
        if val is None or str(val).strip() == "":
            continue
        cig_list.append(str(val).strip())
    return cig_list


def genera_excel_risultato(df: pd.DataFrame) -> bytes:
    """Crea un file Excel formattato a partire dal DataFrame dei risultati."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Risultati CUP"

    for col_idx, col_name in enumerate(COLONNE_RISULTATO, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="0B3D62", end_color="0B3D62", fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row_idx, row in enumerate(df.itertuples(index=False), start=2):
        for col_idx, val in enumerate(row, start=1):
            ws.cell(row=row_idx, column=col_idx, value=val)

    larghezze = [16, 14, 40, 42, 20, 18, 12, 20, 20, 45]
    for i, larg in enumerate(larghezze, start=1):
        ws.column_dimensions[get_column_letter(i)].width = larg

    ws.freeze_panes = "A2"

    buffer = BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def genera_template_excel() -> bytes:
    """Genera un file Excel vuoto con la sola intestazione 'CIG', da usare
    come modello per il caricamento."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "LISTA CIG"
    cell = ws.cell(row=1, column=1, value="CIG")
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill(start_color="0B3D62", end_color="0B3D62", fill_type="solid")
    cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.column_dimensions["A"].width = 20
    # righe di esempio, facoltative, cancellabili dall'utente
    ws.cell(row=2, column=1, value="95833026FC")
    ws.cell(row=3, column=1, value="9456089380")
    buffer = BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


# --------------------------------------------------------------------------
# Interfaccia
# --------------------------------------------------------------------------

st.markdown(
    """
    <div class="info-box">
    Carica un file Excel contenente un elenco di CIG (in qualsiasi colonna la cui
    intestazione contenga la parola "CIG"). L'app interrogherà l'API pubblica di
    ANAC per ciascun codice e produrrà un file scaricabile con CUP, stazione
    appaltante, categoria merceologica (CPV) e date di pubblicazione.
    </div>
    """,
    unsafe_allow_html=True,
)

col_input, col_info = st.columns([2, 1])

with col_input:
    tab_testo, tab_file = st.tabs(["Incolla CIG", "Carica file Excel"])

    cig_list = []

    with tab_testo:
        testo_cig = st.text_area(
            "Inserisci uno o più CIG (uno per riga)",
            height=140,
            placeholder="95833026FC\n9456089380\n...",
        )
        if testo_cig.strip():
            cig_list = [c.strip() for c in testo_cig.splitlines() if c.strip()]

    with tab_file:
        col_uploader, col_template = st.columns([3, 1])
        with col_uploader:
            file_caricato = st.file_uploader("File Excel con una colonna CIG", type=["xlsx"])
        with col_template:
            st.write("")
            st.write("")
            st.download_button(
                label="Scarica template",
                data=genera_template_excel(),
                file_name="template_lista_cig.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        if file_caricato is not None:
            try:
                cig_list = leggi_cig_da_excel(file_caricato)
            except Exception as e:
                st.error(f"Impossibile leggere il file: {e}")

with col_info:
    st.markdown("**Informazioni**")
    st.caption("Fonte dati: API pubblica ANAC — getSmartCig")
    st.caption("Tempo stimato: elaborazione in parallelo, alcuni secondi ogni 10 CIG circa")

cig_list = list(dict.fromkeys(cig_list))  # rimuove duplicati mantenendo l'ordine

if cig_list:
    st.success(f"Trovati **{len(cig_list)}** CIG pronti per l'elaborazione.")

    avvia = st.button("Avvia interrogazione", type="primary")

    if avvia:
        barra_avanzamento = st.progress(0, text="Elaborazione in corso...")
        placeholder_tabella = st.empty()
        risultati = [None] * len(cig_list)
        completati = 0

        with ThreadPoolExecutor(max_workers=min(MAX_WORKER_THREADS, len(cig_list))) as executor:
            future_to_idx = {
                executor.submit(interroga_cig, cig): idx
                for idx, cig in enumerate(cig_list)
            }
            for future in as_completed(future_to_idx):
                idx = future_to_idx[future]
                cig = cig_list[idx]
                risposta = future.result()
                risultati[idx] = estrai_dati(cig, risposta)

                completati += 1
                barra_avanzamento.progress(
                    completati / len(cig_list),
                    text=f"CIG elaborati: {completati} di {len(cig_list)}",
                )

                df_parziale = pd.DataFrame(
                    [r for r in risultati if r is not None], columns=COLONNE_RISULTATO
                )
                placeholder_tabella.dataframe(df_parziale, use_container_width=True, height=350)

        barra_avanzamento.empty()
        st.session_state["risultati"] = risultati

    if "risultati" in st.session_state:
        risultati = st.session_state["risultati"]
        df_finale = pd.DataFrame(risultati, columns=COLONNE_RISULTATO)

        righe_errore = df_finale[df_finale["Codice risposta"].str.startswith("ERRORE", na=False)]

        if len(righe_errore) > 0:
            st.warning(
                f"{len(righe_errore)} CIG hanno restituito un errore di rete "
                "(timeout o errore temporaneo del server ANAC). Puoi riprovare solo quelli."
            )
            if st.button("Riprova i CIG in errore"):
                indici_da_riprovare = righe_errore.index.tolist()
                barra_retry = st.progress(0, text="Nuovo tentativo in corso...")
                completati_retry = 0

                with ThreadPoolExecutor(max_workers=min(MAX_WORKER_THREADS, len(indici_da_riprovare))) as executor:
                    future_to_idx = {
                        executor.submit(interroga_cig, risultati[idx]["CIG"]): idx
                        for idx in indici_da_riprovare
                    }
                    for future in as_completed(future_to_idx):
                        idx = future_to_idx[future]
                        cig = risultati[idx]["CIG"]
                        risposta = future.result()
                        risultati[idx] = estrai_dati(cig, risposta)

                        completati_retry += 1
                        barra_retry.progress(
                            completati_retry / len(indici_da_riprovare),
                            text=f"Nuovo tentativo: {completati_retry} di {len(indici_da_riprovare)}",
                        )

                barra_retry.empty()
                st.session_state["risultati"] = risultati
                st.rerun()

        df_finale = pd.DataFrame(risultati, columns=COLONNE_RISULTATO)

        totale = len(df_finale)
        con_cup = int((df_finale["CUP"].str.strip() != "").sum())
        senza_cup = totale - con_cup
        con_errore = int(df_finale["Codice risposta"].str.startswith("ERRORE").sum())

        st.markdown("### Riepilogo elaborazione")
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("CIG elaborati", totale)
        m2.metric("Con CUP trovato", con_cup)
        m3.metric("Senza CUP", senza_cup)
        m4.metric("Errori di rete", con_errore)

        st.markdown("### Risultati completi")
        st.dataframe(df_finale, use_container_width=True, height=400)

        excel_bytes = genera_excel_risultato(df_finale)
        csv_bytes = df_finale.to_csv(index=False).encode("utf-8-sig")

        col_dl1, col_dl2 = st.columns(2)
        with col_dl1:
            st.download_button(
                label="Scarica risultati (Excel)",
                data=excel_bytes,
                file_name="risultati_cup_cig.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        with col_dl2:
            st.download_button(
                label="Scarica risultati (CSV)",
                data=csv_bytes,
                file_name="risultati_cup_cig.csv",
                mime="text/csv",
                use_container_width=True,
            )
else:
    st.info("Incolla uno o più CIG, oppure carica un file Excel, per iniziare.")

st.markdown("---")
st.caption(
    "Dati recuperati dall'API pubblica dell'Autorità Nazionale Anticorruzione (ANAC). "
    "L'applicazione non memorizza né trasmette i dati a terzi: l'elaborazione avviene solo "
    "durante la sessione attiva."
)
