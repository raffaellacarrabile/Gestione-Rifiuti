import streamlit as st
from datetime import datetime, timedelta
import pandas as pd
import os
import io

# --- CONFIGURAZIONE PAGINA (DEVE ESSERE LA PRIMA ISTRUZIONE) ---
st.set_page_config(
    page_title="Gestione Ritiri Eco", 
    layout="wide", 
    page_icon="🗑️",
    initial_sidebar_state="expanded"
)

# Tentativo di importazione per la gestione dei file Word
try:
    from docx import Document
    from docx.shared import Cm, Pt
    from docx.enum.table import WD_ROW_HEIGHT_RULE
    from docx.enum.section import WD_ORIENT
except ImportError:
    st.error("Modulo 'python-docx' non trovato. Esegui nel terminale: python -m pip install python-docx")

# --- LETTURA IMPOSTAZIONI ---
if not os.path.exists("config_date_extra.txt"):
    with open("config_date_extra.txt", "w", encoding="utf-8") as f: f.write("")
testo_date_extra = open("config_date_extra.txt", "r", encoding="utf-8").read()

if not os.path.exists("config_vietati.txt"):
    with open("config_vietati.txt", "w", encoding="utf-8") as f: f.write("macerie, vernice, batteria, pneumatico")
testo_config_vietati = open("config_vietati.txt", "r", encoding="utf-8").read()
lista_vietati = [p.strip().lower() for p in testo_config_vietati.split(",") if p.strip()]

LIMITI = {"Ingombranti": 10, "Potature": 5}

# --- DEFINIZIONE PERCORSI LOGHI ---
CARTELLE_LOGHI = "LOGHI RIFIUTI"
PATH_STEMMA = os.path.join(CARTELLE_LOGHI, "Stemma-Offida.jpg")
PATH_PICEN = os.path.join(CARTELLE_LOGHI, "Picenambiente_logo_250x60_dark@2x.png")

# --- FUNZIONI DI LETTURA E CALCOLO ---
def carica_dati():
    if os.path.exists("registro_prenotazioni.csv"):
        try:
            return pd.read_csv("registro_prenotazioni.csv", sep=";")
        except:
            pass
    return pd.DataFrame(columns=["Data Ritiro", "Utente", "Via", "Telefono", "Materiali", "Note", "Tipologia Rifiuto", "Data Prenotazione"])

df_totale = carica_dati()

def conta_prenotazioni(tipo_scelto, data_scelta):
    if df_totale.empty: return 0
    return len(df_totale[(df_totale['Tipologia Rifiuto'] == tipo_scelto) & (df_totale['Data Ritiro'] == data_scelta)])

def genera_date_ritiro(extra_str):
    date_lista = []
    oggi = datetime.now().date()
    corrente = datetime.now().replace(day=1).date()
    
    for _ in range(6):
        giorni_a_merc = (2 - corrente.weekday() + 7) % 7
        data_ritiro = corrente + timedelta(days=giorni_a_merc)
        if data_ritiro >= oggi:
            date_lista.append(data_ritiro)
        corrente = (corrente + timedelta(days=32)).replace(day=1)
        
    if extra_str:
        for d_str in extra_str.split(','):
            d_str = d_str.strip()
            if d_str:
                try:
                    d_obj = datetime.strptime(d_str, "%d/%m/%Y").date()
                    if d_obj >= oggi and d_obj not in date_lista:
                        date_lista.append(d_obj)
                except ValueError:
                    pass
                    
    date_lista.sort()
    formatted_dates = [d.strftime("%d/%m/%Y") for d in date_lista[:10]]
    formatted_dates.append("Data Extra")
    return formatted_dates

DATE_DISPONIBILI = genera_date_ritiro(testo_date_extra)

# --- SUDDIVISIONE DATE (ARCHIVIAZIONE INTELLIGENTE) ---
date_future_attive = []
date_passate_storico = []
oggi_comparazione = datetime.now().date()

if not df_totale.empty:
    date_registrate = df_totale['Data Ritiro'].unique()
    for d in date_registrate:
        if d == "Data Extra":
            date_future_attive.append(d)
        else:
            try:
                d_obj = datetime.strptime(d, "%d/%m/%Y").date()
                if d_obj >= oggi_comparazione:
                    date_future_attive.append(d)
                else:
                    date_passate_storico.append(d)
            except ValueError:
                date_future_attive.append(d)

def ordina_date(date_list):
    def parse_date(d):
        if d == "Data Extra": return datetime.max.date()
        try: return datetime.strptime(d, "%d/%m/%Y").date()
        except: return datetime.max.date()
    return sorted(date_list, key=parse_date, reverse=True)

date_future_attive = ordina_date(date_future_attive)
date_passate_storico = ordina_date(date_passate_storico)

# --- GESTIONE STATO ---
if 'count' not in st.session_state:
    st.session_state.count = 0
    
if "radio_tipo" not in st.session_state:
    st.session_state.radio_tipo = "Ingombranti"

def aggiorna_data_libera():
    tipo_attuale = st.session_state.radio_tipo
    for d in DATE_DISPONIBILI:
        if d != "Data Extra":
            occ = conta_prenotazioni(tipo_attuale, d)
            if occ < LIMITI[tipo_attuale]:
                st.session_state.sel_data = d
                return
    st.session_state.sel_data = DATE_DISPONIBILI[0]

if "sel_data" not in st.session_state:
    aggiorna_data_libera()

def pulisci_campi():
    st.session_state.count += 1
    st.rerun()

# --- MODULI EXPORT E IMPORT WORD ---
def genera_documento_word_tipo(data_ritiro, df_dati, tipo_rifiuto):
    nome_template = f"modello_{tipo_rifiuto.lower()}.docx"
    df_tipo = df_dati[df_dati['Tipologia Rifiuto'] == tipo_rifiuto]
    
    # Impostazione rigida: 6 righe massimo per pagina
    chunk_size = 6
    min_pages = 2 if tipo_rifiuto == 'Ingombranti' else 1
    num_pages = max(min_pages, (len(df_tipo) + chunk_size - 1) // chunk_size)
    num_pages = max(1, num_pages)
    
    # Tagliamo i dati in blocchi (chunks) da 6 record ciascuno
    df_chunks = [df_tipo.iloc[i*chunk_size : (i+1)*chunk_size] for i in range(num_pages)]
    
    # --- OPZIONE A: SE IL MODELLO ESISTE NELLA CARTELLA ---
    if os.path.exists(nome_template):
        doc = Document(nome_template)
        
        # 1. Compilazione Intestazione (Cerca [DATA] e [TIPO])
        for section in doc.sections:
            for paragraph in section.header.paragraphs:
                if '[DATA]' in paragraph.text:
                    paragraph.text = paragraph.text.replace('[DATA]', data_ritiro)
                if '[TIPO]' in paragraph.text:
                    paragraph.text = paragraph.text.replace('[TIPO]', tipo_rifiuto.upper())
                    
        # 2. Compilazione Tabelle
        if len(doc.tables) > 0:
            # Salviamo l'intestazione della primissima tabella come riferimento
            header_cells = [cell.text for cell in doc.tables[0].rows[0].cells]
            
            for chunk_idx, chunk in enumerate(df_chunks):
                # Se il modello ha già una tabella per questa pagina, USIAMO QUELLA
                if chunk_idx < len(doc.tables):
                    current_table = doc.tables[chunk_idx]
                    current_row_idx = 1 # Inizia a scrivere dalla riga 2 (salta l'intestazione)
                    
                    # FORZATURA SALTO PAGINA: se non è la prima tabella, la spinge su un foglio nuovo
                    if chunk_idx > 0:
                        try:
                            current_table.rows[0].cells[0].paragraphs[0].paragraph_format.page_break_before = True
                        except:
                            pass
                else:
                    # Se i record sono tantissimi e il modello è finito, aggiungiamo una nuova tabella
                    # Creiamo la tabella direttamente, senza paragrafi vuoti di intermezzo
                    current_table = doc.add_table(rows=1, cols=len(header_cells))
                    current_table.style = doc.tables[0].style
                    
                    # Forza il salto pagina direttamente sulla prima cella della nuova tabella
                    try:
                        current_table.rows[0].cells[0].paragraphs[0].paragraph_format.page_break_before = True
                    except: pass
                    
                    try:
                        current_table.rows[0].height = Cm(1.2)
                        current_table.rows[0].height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
                    except: pass
                    
                    for j, text in enumerate(header_cells):
                        cell = current_table.rows[0].cells[j]
                        cell.text = text
                        # GRASSETTO APPLICATO ALLE INTESTAZIONI DELLA NUOVA TABELLA
                        for paragraph in cell.paragraphs:
                            for run in paragraph.runs: 
                                run.font.bold = True
                    current_row_idx = 1
                
                # Compiliamo le esatte 6 righe previste per questa pagina/tabella
                for i in range(chunk_size):
                    # Se ci sono righe vuote già pronte nel modello, le riempiamo
                    if current_row_idx < len(current_table.rows):
                        row = current_table.rows[current_row_idx]
                    else:
                        # Altrimenti aggiungiamo una riga alla tabella
                        row = current_table.add_row()
                        try:
                            # Riga abbassata da 2.3 a 2.2 cm per evitare lo scatto a fine pagina
                            row.height = Cm(2.2)
                            row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
                        except: pass
                        
                    row_cells = row.cells
                    
                    if i < len(chunk):
                        record = chunk.iloc[i]
                        data_str = str(record['Data Prenotazione'])
                        data_corta = data_str[:5] if len(data_str) >= 5 else data_str
                        
                        valori = [
                            data_corta,
                            str(record['Utente']) if pd.notna(record['Utente']) else "",
                            str(record['Via']) if pd.notna(record['Via']) else "",
                            str(record['Telefono']) if pd.notna(record['Telefono']) else "",
                            str(record['Materiali']) if pd.notna(record['Materiali']) else "",
                            str(record['Note']) if pd.notna(record['Note']) else ""
                        ]
                    else:
                        # Lascia le celle vuote (ma alte per mantenere lo spazio di scrittura)
                        valori = ["", "", "", "", "", ""]
                        
                    for j in range(min(len(valori), len(row_cells))):
                        row_cells[j].text = valori[j]
                        
                    current_row_idx += 1
                
        buffer = io.BytesIO()
        doc.save(buffer)
        return buffer.getvalue()
        
    # --- OPZIONE B: FALLBACK (Se il file modello_xxx.docx non viene trovato) ---
    else:
        doc = Document()
        for section in doc.sections:
            section.orientation = WD_ORIENT.LANDSCAPE
            section.page_width = Cm(29.7)
            section.page_height = Cm(21.0)
            section.top_margin = Cm(1.27)
            section.bottom_margin = Cm(1.27)
            section.left_margin = Cm(1.27)
            section.right_margin = Cm(1.27)
            
        style = doc.styles['Normal']
        font = style.font
        font.name = 'Calibri'
        font.size = Pt(10)
        
        colonne_export = ["DATA PRENOT.NE", "UTENTE", "VIA", "TELEFONO", "TIPOLOGIA RIFUTO", "NOTE"]
        
        for chunk_idx, chunk in enumerate(df_chunks):
            # Il titolo gestisce il salto pagina per le tabelle successive
            h = doc.add_heading(f'{tipo_rifiuto.upper()} - RITIRO DEL {data_ritiro} (Pag. {chunk_idx + 1})', level=1)
            if chunk_idx > 0:
                h.paragraph_format.page_break_before = True
                
            table = doc.add_table(rows=1, cols=len(colonne_export))
            table.style = 'Table Grid'
            
            table.rows[0].height = Cm(1.2)
            table.rows[0].height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
            for j, nome_col in enumerate(colonne_export):
                cell = table.rows[0].cells[j]
                cell.text = nome_col
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs: run.font.bold = True
                
            for i in range(chunk_size):
                row = table.add_row()
                row.height = Cm(2.2)
                row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
                row_cells = row.cells
                
                if i < len(chunk):
                    record = chunk.iloc[i]
                    data_str = str(record['Data Prenotazione'])
                    data_corta = data_str[:5] if len(data_str) >= 5 else data_str
                    valori = [
                        data_corta,
                        str(record['Utente']) if pd.notna(record['Utente']) else "",
                        str(record['Via']) if pd.notna(record['Via']) else "",
                        str(record['Telefono']) if pd.notna(record['Telefono']) else "",
                        str(record['Materiali']) if pd.notna(record['Materiali']) else "",
                        str(record['Note']) if pd.notna(record['Note']) else ""
                    ]
                else:
                    valori = ["", "", "", "", "", ""]
                    
                for j in range(len(colonne_export)):
                    row_cells[j].text = valori[j]

        buffer = io.BytesIO()
        doc.save(buffer)
        return buffer.getvalue()

def importa_da_docx(file_upload):
    try:
        doc = Document(file_upload)
        full_text = []
        for table in doc.tables:
            for row in table.rows:
                row_data = []
                for cell in row.cells:
                    cell_text = cell.text.replace('\n', ' ').strip()
                    if ',' in cell_text: cell_text = f'"{cell_text}"'
                    row_data.append(cell_text)
                if any(row_data): full_text.append(",".join(row_data))

        for para in doc.paragraphs:
            if para.text.strip(): full_text.append(para.text.strip())
        
        csv_data = "\n".join(full_text)
        if not csv_data.strip(): return None
            
        lines = csv_data.split('\n')
        cleaned_lines = []
        header_found = False
        for line in lines:
            if "DATA PRENOT.NE" in line.upper() or "UTENTE" in line.upper():
                if header_found: continue
                header_found = True
            cleaned_lines.append(line)
            
        df_import = pd.read_csv(io.StringIO("\n".join(cleaned_lines)), sep=",", on_bad_lines='skip', skipinitialspace=True)
        df_import.columns = df_import.columns.str.strip().str.upper()
        return df_import
    except Exception as e:
        st.error(f"Errore elaborazione Word: {e}")
        return None

# --- FUNZIONE GRAFICA PER TABELLE TURNI ---
def renderizza_tabelle_turno(d, df_data_turno, df_principale, expanded=False):
    """Renderizza la sezione editor e i bottoni export per una specifica data"""
    with st.expander(f"📅 TURNI DEL: {d}", expanded=expanded):
        colonne_ordine = ["Utente", "Via", "Telefono", "Materiali", "Note", "Data Prenotazione", "Tipologia Rifiuto"]
        tab_col1, tab_col2 = st.columns(2)
        
        with tab_col1:
            st.markdown('<div class="table-header header-ingombranti">🛋️ INGOMBRANTI</div>', unsafe_allow_html=True)
            df_ing = df_data_turno[df_data_turno['Tipologia Rifiuto'] == "Ingombranti"][colonne_ordine]
            df_edited_ing = st.data_editor(df_ing, key=f"editor_ing_{d}", use_container_width=True, hide_index=True, num_rows="dynamic")
            st.caption(f"Totale Ingombranti: {len(df_ing)} / {LIMITI['Ingombranti']}")

        with tab_col2:
            st.markdown('<div class="table-header header-potature">🌿 POTATURE</div>', unsafe_allow_html=True)
            df_pot = df_data_turno[df_data_turno['Tipologia Rifiuto'] == "Potature"][colonne_ordine]
            df_edited_pot = st.data_editor(df_pot, key=f"editor_pot_{d}", use_container_width=True, hide_index=True, num_rows="dynamic")
            st.caption(f"Totale Potature: {len(df_pot)} / {LIMITI['Potature']}")
        
        st.write("")
        col_salva, col_esporta_ing, col_esporta_pot = st.columns([2, 1, 1])
        
        with col_salva:
            if st.button(f"💾 SALVA MODIFICHE", key=f"save_{d}", use_container_width=True):
                df_edited_ing['Tipologia Rifiuto'], df_edited_pot['Tipologia Rifiuto'] = "Ingombranti", "Potature"
                df_edited_ing['Data Ritiro'], df_edited_pot['Data Ritiro'] = d, d
                df_data_nuovo = pd.concat([df_edited_ing, df_edited_pot], ignore_index=True)
                df_altre_date = df_principale[df_principale['Data Ritiro'] != d]
                df_finale = pd.concat([df_altre_date, df_data_nuovo], ignore_index=True)
                df_finale.to_csv("registro_prenotazioni.csv", index=False, sep=";", encoding="utf-8-sig")
                st.toast("Registri aggiornati!", icon="💾")
                st.rerun()
        
        with col_esporta_ing:
            st.download_button(
                label=f"📥 WORD INGOMBRANTI",
                data=genera_documento_word_tipo(d, df_data_turno, "Ingombranti"),
                file_name=f"Ingombranti_{d.replace('/', '-')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True, key=f"export_ing_{d}"
            )
            
        with col_esporta_pot:
            st.download_button(
                label=f"📥 WORD POTATURE",
                data=genera_documento_word_tipo(d, df_data_turno, "Potature"),
                file_name=f"Potature_{d.replace('/', '-')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True, key=f"export_pot_{d}"
            )

# --- SIDEBAR: LOGHI, IMPOSTAZIONI E IMPORTAZIONE ---
with st.sidebar:
    
    col_logo_sx, col_logo_dx = st.columns([1, 1.5])
    with col_logo_sx:
        if os.path.exists(PATH_STEMMA):
            st.image(PATH_STEMMA, width=60)
        else:
            st.caption("🏛️ Offida")
    with col_logo_dx:
        if os.path.exists(PATH_PICEN):
            st.image(PATH_PICEN, width=130)
        else:
            st.caption("🌱 Picenambiente")
            
    st.markdown("---")
    
    st.markdown("## ⚙️ IMPOSTAZIONI")
    nuovo_testo_vietati = st.text_area("Materiali VIETATI (separati da virgola):", value=testo_config_vietati, height=120)
    
    st.markdown("### 📅 DATE EXTRA")
    st.caption("Aggiungi turni straordinari separati da virgola (es. 15/04/2026)")
    nuovo_testo_date = st.text_area("Date Straordinarie:", value=testo_date_extra, height=80)

    if st.button("💾 SALVA IMPOSTAZIONI", use_container_width=True):
        with open("config_vietati.txt", "w", encoding="utf-8") as f: f.write(nuovo_testo_vietati)
        with open("config_date_extra.txt", "w", encoding="utf-8") as f: f.write(nuovo_testo_date)
        st.success("Impostazioni salvate!")
        st.rerun()

    st.markdown("---")
    st.markdown("## 📥 IMPORTA DA WORD (.docx)")
    uploaded_file = st.file_uploader("Carica il file con i dati", type="docx")
    
    if uploaded_file:
        df_preview = importa_da_docx(uploaded_file)
        if df_preview is not None and not df_preview.empty:
            st.write("Dati riconosciuti:")
            st.dataframe(df_preview.head(3), use_container_width=True)
            
            import_data_ritiro = st.selectbox("Assegna alla Data Ritiro:", DATE_DISPONIBILI, key="import_date")
            import_tipo = st.radio("Tipologia Rifiuto:", ["Ingombranti", "Potature"], key="import_tipo")
            
            if st.button("🚀 CONFERMA IMPORTAZIONE", use_container_width=True):
                new_rows = []
                for _, row in df_preview.iterrows():
                    utente_val = row.get('UTENTE', '')
                    via_val = row.get('VIA', '')
                    if pd.isna(utente_val) and pd.isna(via_val): continue
                        
                    materiali_val = row.get('TIPOLOGIA RIFUTO', row.get('TIPOLOGIA RIFIUTO', ''))
                    new_rows.append({
                        "Data Ritiro": import_data_ritiro, "Utente": str(utente_val) if pd.notna(utente_val) else "",
                        "Via": str(via_val) if pd.notna(via_val) else "", "Telefono": str(row.get('TELEFONO', '')) if pd.notna(row.get('TELEFONO')) else "",
                        "Materiali": str(materiali_val) if pd.notna(materiali_val) else "", "Note": str(row.get('NOTE', '')) if pd.notna(row.get('NOTE')) else "",
                        "Tipologia Rifiuto": import_tipo, "Data Prenotazione": str(row.get('DATA PRENOT.NE', '')) if pd.notna(row.get('DATA PRENOT.NE')) else datetime.now().strftime("%d/%m/%Y")
                    })
                if new_rows:
                    df_new = pd.DataFrame(new_rows)
                    file_esiste = os.path.exists("registro_prenotazioni.csv")
                    df_new.to_csv("registro_prenotazioni.csv", mode='a', index=False, sep=";", header=not file_esiste, encoding="utf-8-sig")
                    st.success(f"Caricamento completato! ({len(new_rows)} prenotazioni)")
                    st.rerun()

# --- STILI CSS DINAMICI ---
is_potature = st.session_state.radio_tipo == "Potature"
theme_color = "#10b981" if is_potature else "#1e3a8a"

st.markdown(f"""
    <style>
    header {{background-color: transparent !important; box-shadow: none !important;}}
    #MainMenu {{visibility: hidden;}}
    footer {{visibility: hidden;}}
    .stApp {{ background-color: #f8f9fa; }}
    .main-title {{ color: {theme_color}; font-size: 2.5rem !important; font-weight: 800; text-align: center; margin-top: 0rem; margin-bottom: 0.5rem; transition: color 0.5s ease; }}
    [data-testid="stVerticalBlockBorderWrapper"] {{ border-color: {theme_color} !important; border-width: 2px !important; background-color: white !important; transition: all 0.5s ease; }}
    .stButton>button {{ border-radius: 12px; height: 3.5em; font-weight: bold; }}
    [data-testid="stDownloadButton"]>button {{ background-color: #1e293b !important; color: #ffffff !important; border: none; }}
    [data-testid="stDownloadButton"]>button:hover {{ background-color: #0f172a !important; }}
    .table-header {{ padding: 10px; border-radius: 8px; margin-bottom: 5px; font-weight: bold; text-align: center; color: white; }}
    .header-ingombranti {{ background-color: #1e40af; }}
    .header-potature {{ background-color: #065f46; }}
    .custom-banner {{ padding: 12px; border-radius: 12px 12px 0 0; color: white; text-align: center; font-weight: 800; font-size: 1.3rem; background-color: {theme_color}; margin-bottom: -15px; position: relative; z-index: 10; transition: background-color 0.5s ease; }}
    .block-container {{ padding-top: 1.5rem !important; }}
    .stTabs [data-baseweb="tab-list"] {{ gap: 24px; margin-bottom: 0px; }}
    .stTabs [data-baseweb="tab"] {{ height: 50px; white-space: pre-wrap; background-color: transparent; border-radius: 4px 4px 0px 0px; padding: 10px 16px; font-weight: 600; font-size: 1.1rem; }}
    .stTabs [aria-selected="true"] {{ color: {theme_color} !important; border-bottom-color: {theme_color} !important; }}
    </style>
    """, unsafe_allow_html=True)

st.markdown('<h1 class="main-title">Pannello Operativo Ritiri</h1>', unsafe_allow_html=True)

tab_prenotazioni, tab_dashboard, tab_storico = st.tabs(["📝 Prenotazioni e Turni", "📊 Dashboard Statistiche", "🗄️ Archivio Storico"])

with tab_prenotazioni:
    col_setup1, col_setup2 = st.columns([2, 1])
    with col_setup1:
        tipo = st.radio("1️⃣ SELEZIONA TIPOLOGIA RIFIUTO:", ["Ingombranti", "Potature"], horizontal=True, key="radio_tipo", on_change=aggiorna_data_libera)
        data_ritiro_eff = st.selectbox("2️⃣ SCEGLI LA DATA (Auto-selezionata la prima libera):", DATE_DISPONIBILI, key="sel_data")
    with col_setup2:
        occupati = conta_prenotazioni(tipo, data_ritiro_eff)
        rimanenti = LIMITI[tipo] - occupati
        if data_ritiro_eff != "Data Extra":
            if rimanenti <= 0: st.error(f"### 🔴 PIENO\nPosti: {occupati}/{LIMITI[tipo]}")
            elif rimanenti <= 2: st.warning(f"### 🟡 QUASI PIENO\nDisponibili: {rimanenti}")
            else: st.success(f"### 🟢 DISPONIBILE\nPosti Liberi: {rimanenti}")
        else:
            st.info("### 🔵 EXTRA\nSenza limiti")

    icona = "🛋️" if tipo == "Ingombranti" else "🌿"
    st.markdown(f'<div class="custom-banner">{icona} MODULO DI REGISTRAZIONE: {tipo.upper()}</div>', unsafe_allow_html=True)

    with st.container(border=True):
        st.markdown("<div style='margin-top: 15px;'></div>", unsafe_allow_html=True)
        r1c1, r1c2 = st.columns(2)
        with r1c1: utente = st.text_input("👤 Nome e Cognome Utente", key=f"utente_{st.session_state.count}", placeholder="Mario Rossi")
        with r1c2: telefono = st.text_input("📞 Recapito Telefonico", key=f"tel_{st.session_state.count}", placeholder="333 1234567")
        via = st.text_input("📍 Via e Numero Civico (Indirizzo Completo)", key=f"via_{st.session_state.count}", placeholder="Es: Via delle Camelie 15, Interno 2")
        r3c1, r3c2 = st.columns([1, 1])
        with r3c1: descrizione_raw = st.text_area("📦 Elenco Materiali (Uno per riga):", height=120, key=f"desc_{st.session_state.count}", placeholder="Divano\n2 Materassi")
        with r3c2: note_libere = st.text_area("📝 Note Operatore (Dettagli logistici, orari, posizionamento):", height=120, key=f"note_{st.session_state.count}", placeholder="Dettagli extra...")

        if descrizione_raw:
            alert = [p for p in lista_vietati if p in descrizione_raw.lower()]
            if alert: st.error(f"🚨 **MATERIALE VIETATO RILEVATO:** {', '.join(alert).upper()}")
            else: st.success("✅ Materiali conformi.")

        st.write("")
        col_btn1, col_btn2 = st.columns(2)
        with col_btn1:
            if st.button(f"✅ REGISTRA {tipo.upper()}", use_container_width=True):
                if utente and via:
                    righe = descrizione_raw.split('\n')
                    elenco_pulito = "\n".join([f"• {r.strip()}" for r in righe if r.strip()])
                    nuova_entry = {
                        "Data Ritiro": data_ritiro_eff, "Utente": utente, "Via": via, "Telefono": telefono,
                        "Materiali": elenco_pulito, "Note": note_libere, "Tipologia Rifiuto": tipo,
                        "Data Prenotazione": datetime.now().strftime("%d/%m/%Y %H:%M")
                    }
                    file_esiste = os.path.exists("registro_prenotazioni.csv")
                    pd.DataFrame([nuova_entry]).to_csv("registro_prenotazioni.csv", mode='a', index=False, sep=";", header=not file_esiste, encoding="utf-8-sig")
                    st.toast(f"Prenotazione {tipo} salvata!", icon="✅")
                    st.session_state.count += 1
                    
                    if conta_prenotazioni(tipo, data_ritiro_eff) >= LIMITI[tipo]:
                        if "sel_data" in st.session_state:
                            del st.session_state["sel_data"]
                            
                    st.rerun()
                else: st.warning("⚠️ Inserisci almeno Nome e Via del cliente.")
        with col_btn2:
            if st.button("🧹 SVUOTA MODULO", use_container_width=True): pulisci_campi()

    st.markdown("---")
    st.subheader("📆 Prossimi Turni in Programma")
    if len(date_future_attive) > 0:
        for d in date_future_attive:
            df_data_turno = df_totale[df_totale['Data Ritiro'] == d].copy()
            renderizza_tabelle_turno(d, df_data_turno, df_totale, expanded=(d == data_ritiro_eff))
    else: st.info("Nessuna prenotazione per i turni futuri.")

with tab_dashboard:
    st.subheader("📊 Analisi e Flussi di Lavoro")
    if not df_totale.empty:
        tot_ingombranti = len(df_totale[df_totale['Tipologia Rifiuto'] == 'Ingombranti'])
        tot_potature = len(df_totale[df_totale['Tipologia Rifiuto'] == 'Potature'])
        m1, m2, m3 = st.columns(3)
        m1.metric("Totale Prenotazioni Storiche", len(df_totale))
        m2.metric("Totale Ingombranti", tot_ingombranti)
        m3.metric("Totale Potature", tot_potature)
        st.markdown("---")
        st.write("### 📈 Andamento Prenotazioni per Data")
        chart_data = df_totale.groupby(['Data Ritiro', 'Tipologia Rifiuto']).size().unstack(fill_value=0)
        st.bar_chart(chart_data)
        st.caption("Il grafico mostra il volume di ritiri (Ingombranti vs Potature) organizzati per data. Utile per capire i picchi di lavoro stagionali.")
    else: st.info("Inizia ad inserire delle prenotazioni per visualizzare le statistiche!")

with tab_storico:
    st.subheader("🗄️ Turni Passati Archiviati")
    st.write("Qui trovi automaticamente tutte le prenotazioni relative a date già trascorse. L'archivio viene ripulito per lasciare la schermata principale sempre ordinata.")
    if len(date_passate_storico) > 0:
        for d in date_passate_storico:
            df_data_turno = df_totale[df_totale['Data Ritiro'] == d].copy()
            renderizza_tabelle_turno(d, df_data_turno, df_totale, expanded=False)
    else: st.success("Nessun turno da archiviare. L'archivio storico è pulito!")
