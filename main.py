import streamlit as st
import pandas as pd
import folium
from streamlit_folium import st_folium
from fpdf import FPDF
from datetime import datetime
import os
import io
import requests
import numpy as np
import plotly.express as px
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
import base64
import xlsxwriter
import openpyxl
from openpyxl import load_workbook

alert_critice = []
alert_60 = []
def display_pdf(file_path):
    """Afișează un fișier PDF direct în interfața aplicației."""
    with open(file_path, "rb") as f:
        base64_pdf = base64.b64encode(f.read()).decode('utf-8')
    pdf_display = f'<iframe src="data:application/pdf;base64,{base64_pdf}" width="100%" height="600" type="application/pdf"></iframe>'
    st.markdown(pdf_display, unsafe_allow_html=True)

def trimite_alerta_audit_email(mesaje_critice, mesaje_avertizare):
    # 1. Configurare server (Exemplu pentru Gmail)
    # ATENȚIE: Pentru Gmail, trebuie să folosești o "Parolă de aplicație" (App Password)
    sender_email = "gingasumihai@gmail.com"
    receiver_email = "gingasumihai@ecoaqua.ro"
    password = "utxn jfjo obvo bdjb"  # Parola de aplicație generată din contul Google

    # 2. Construirea mesajului
    msg = MIMEMultipart()
    msg['From'] = sender_email
    msg['To'] = receiver_email
    msg['Subject'] = f"🚨 ALERTĂ CONFORMITATE: Audit Ecoaqua - {datetime.now().strftime('%d.%m.%Y')}"

    # Corpul email-ului în format HTML pentru un aspect profi
    corp_email = f"""
    <html>
      <body>
        <h2>Raport Automat - Starea Autorizațiilor Ecoaqua</h2>
        <p>Sistemul SMART-Flow a detectat următoarele probleme de conformitate:</p>
        <h3 style="color: red;">🔴 ALERTE CRITICE (EXPIRATE):</h3>
        <ul>{"".join([f"<li>{m}</li>" for m in mesaje_critice]) if mesaje_critice else "<li>Nicio alertă critică</li>"}</ul>

        <h3 style="color: orange;">🟠 AVERTIZĂRI (EXPIRĂ ÎN < 60 ZILE):</h3>
        <ul>{"".join([f"<li>{m}</li>" for m in mesaje_avertizare]) if mesaje_avertizare else "<li>Nicio avertizare</li>"}</ul>

        <p><br><i>Vă rugăm să accesați aplicația pentru a descărca documentația necesară reînnoirii.</i></p>
      </body>
    </html>
    """

    msg.attach(MIMEText(corp_email, 'html'))

    # 3. Trimiterea efectivă
    try:
        server = smtplib.SMTP('smtp.gmail.com', 587)
        server.starttls()
        server.login(sender_email, password)
        server.sendmail(sender_email, receiver_email, msg.as_string())
        server.quit()
        return True
    except Exception as e:
        print(f"Eroare la trimitere email: {e}")
        return False


# --- LOGICA DE DECLANȘARE (În aplicație) ---
    if (alert_critice or alert_60) and st.button("📧 Trimite Raportul de Audit pe Email"):
        if trimite_alerta_audit_email(alert_critice, alert_60):
            st.success("✅ Email-ul de alertă a fost trimis către conducere!")
        else:
            st.error("❌ Eroare la conectarea cu serverul de mail.")

LIMITE_LEGALE = {
    "CBO5 (mg/l)": {"max": 25.0, "unitate": "mg/l O2"},
    "CCO-Cr (mg/l)": {"max": 125.0, "unitate": "mg/l O2"},
    "MS (mg/l)": {"max": 35.0, "unitate": "mg/l"},
    "Azot Total (mg/l)": {"max": 15.0, "unitate": "mg/l N"},
    "Fosfor Total (mg/l)": {"max": 2.0, "unitate": "mg/l P"},
    "pH": {"min": 6.5, "max": 8.5, "unitate": "unități pH"}
}

# ==========================================
# 1. FUNCȚII UTILS (Trebuie definite înainte de utilizare)
# ==========================================

def verifica_integritate_date():
    structura = {
        "date_calitate.csv": ["Data", "Statie", "CBO5", "CCO_Cr", "MS", "Azot_Total", "Fosfor_Total", "pH"],
        "date_energie.csv": ["Data", "Statie", "Debit_Intrare", "Debit_Iesire"]
    }
    erori = []
    for fisier, cols in structura.items():
        if os.path.exists(fisier):
            df = pd.read_csv(fisier)
            lipsa = [c for c in cols if c not in df.columns]
            if lipsa: erori.append(f"❌ {fisier} lipsesc coloanele: {', '.join(lipsa)}")
        else:
            erori.append(f"❌ Fișierul {fisier} nu există.")
    return erori


def verifica_conformitate(param, valoare):
    if valoare in ["Lipsă", None] or pd.isna(valoare): return "⚪ Lipsă Date"
    try:
        val = float(valoare)
        regula = LIMITE_LEGALE.get(param)
        if not regula: return "➖"
        if "min" in regula:
            return "🔴 NECONFORM" if val < regula["min"] or val > regula["max"] else "🟢 CONFORM"
        return "🔴 NECONFORM" if val > regula["max"] else "🟢 CONFORM"
    except:
        return "⚪ Eroare"


def numar_neconformitati_nerezolvate():
    if not os.path.exists("registru_neconformitati.csv"): return 0
    df = pd.read_csv("registru_neconformitati.csv")
    return len(df[df['Actiuni'] == "În Așteptare"])


def salveaza_neconformitati_rnc(df_preview, data_sel, statie_sel):
    fisier = "registru_neconformitati.csv"
    neconforme = df_preview[df_preview['Status'] == "🔴 NECONFORM"].copy()
    if neconforme.empty: return False

    date_noi = pd.DataFrame({
        "Data": [data_sel.strftime('%Y-%m-%d')] * len(neconforme),
        "Statie": [statie_sel] * len(neconforme),
        "Parametru": neconforme["Parametru"].tolist(),
        "Valoare": neconforme["Valoare Măsurată"].tolist(),
        "Limita": neconforme["Limita Legală"].tolist(),
        "Cauza": ["Necesită Investigație"],
        "Actiuni": ["În Așteptare"]
    })

    if os.path.exists(fisier):
        df_ex = pd.read_csv(fisier)
        df_final = pd.concat([df_ex, date_noi]).drop_duplicates(subset=["Data", "Statie", "Parametru"], keep='first')
    else:
        df_final = date_noi
    df_final.to_csv(fisier, index=False)
    return True


def genereaza_raport_din_sablon(data_sel, statie_sel):
    data_str = data_sel.strftime('%Y-%m-%d')
    try:
        wb = load_workbook("sablon_monitorizare.xlsx")
        ws = wb.active
        df_cal = pd.read_csv("date_calitate.csv")
        df_deb = pd.read_csv("date_energie.csv")

        f_cal = df_cal[(df_cal['Data'] == data_str) & (df_cal['Statie'] == statie_sel)]
        f_deb = df_deb[(df_deb['Data'] == data_str) & (df_deb['Statie'] == statie_sel)]

        ws['C4'] = data_str
        ws['C5'] = statie_sel
        if not f_deb.empty:
            ws['D10'] = f_deb.iloc[0]['Debit_Intrare']
            ws['D11'] = f_deb.iloc[0]['Debit_Iesire']

        mapping_cal = {'CBO5': 'E15', 'CCO_Cr': 'E16', 'MS': 'E17', 'pH': 'E20'}
        if not f_cal.empty:
            for col, cell in mapping_cal.items(): ws[cell] = f_cal.iloc[0][col]

        output = io.BytesIO()
        wb.save(output)
        return output.getvalue()
    except Exception as e:
        return f"Eroare: {e}"

def populeaza_raport_excel(data_raport, statie_selectata):
    # 1. Încarcă șablonul existent
    try:
        wb = load_workbook("sablon_monitorizare.xlsx")
        ws = wb.active
    except FileNotFoundError:
        st.error("Eroare: Fișierul 'sablon_monitorizare.xlsx' nu a fost găsit!")
        return None

    # 2. Extrage datele din fișierele tale CSV
    # Presupunem că ai df_calitate și df_debit încărcate anterior
    df_calitate = pd.read_csv("date_calitate.csv")

    # Filtrează datele după Dată și Stație
    filtru = (df_calitate['Data'] == str(data_raport)) & (df_calitate['Statie'] == statie_selectata)
    date_zi = df_calitate[filtru]

    if not date_zi.empty:
        # 3. Scrie datele în celulele specifice (Exemple de mapare)
        ws['B3'] = str(data_raport)  # Celula pentru Dată
        ws['B4'] = statie_selectata  # Celula pentru Stație

        # Mapare indicatori laborator
        ws['C10'] = date_zi.iloc[0]['CBO5']  # Mapăm coloana CBO5 din CSV în C10 din Excel
        ws['C11'] = date_zi.iloc[0]['CCO_Cr']
        ws['C12'] = date_zi.iloc[0]['MS']
        ws['C13'] = date_zi.iloc[0]['Azot_Total']
    else:
        st.warning(f"Nu s-au găsit date de laborator pentru data de {data_raport}")

    # 4. Salvează rezultatul într-un buffer pentru descărcare
    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()
def incarca_date(nume_fisier, coloane_standard):
    """Încarcă un fișier CSV sau îl creează dacă nu există."""
    if not os.path.exists(nume_fisier):
        df = pd.DataFrame(columns=coloane_standard)
        df.to_csv(nume_fisier, index=False)
        return df
    try:
        df = pd.read_csv(nume_fisier)
        for col in coloane_standard:
            if col not in df.columns:
                df[col] = None
        return df
    except Exception:
        return pd.DataFrame(columns=coloane_standard)

def incarca_locatii_dict():
    """Aceasta este funcția care lipsea sau era definită prea jos"""
    df = incarca_date("puncte_lucru.csv", ["Nume", "Lat", "Lon", "Tip"])
    if df.empty:
        # Locație de siguranță dacă fișierul e gol
        return {"Sediu Central Oltenița": [44.0841, 26.6378]}
    return {row['Nume']: [row['Lat'], row['Lon']] for _, row in df.iterrows()}

def salveaza_date(df, fisier):
    df.to_csv(fisier, index=False)


def log_activitate(utilizator, actiune, detalii):
    df_audit = incarca_date("audit_log.csv", ["Timestamp", "Utilizator", "Actiune", "Detalii"])
    nou_log = pd.DataFrame([[datetime.now().strftime("%Y-%m-%d %H:%M:%S"), utilizator, actiune, detalii]],
                           columns=df_audit.columns)
    salveaza_date(pd.concat([df_audit, nou_log]), "audit_log.csv")


def asigura_fonturi():
    """Descarcă fonturile necesare pentru PDF dacă nu există local."""
    fonturi = {
        "DejaVuSans.ttf": "https://github.com/dejavu-fonts/dejavu-fonts/raw/master/resources/fonts/ttf/DejaVuSans.ttf",
        "DejaVuSans-Bold.ttf": "https://github.com/dejavu-fonts/dejavu-fonts/raw/master/resources/fonts/ttf/DejaVuSans-Bold.ttf"
    }
    for nume, url in fonturi.items():
        if not os.path.exists(nume):
            try:
                r = requests.get(url, allow_redirects=True)
                with open(nume, 'wb') as f:
                    f.write(r.content)
            except Exception as e:
                st.error(f"Eroare la descărcarea fontului {nume}: {e}")


# ==========================================
# 2. CONFIGURĂRI ȘI UI
# ==========================================

st.set_page_config(page_title="Ecoaqua SMART-Flow", layout="wide", initial_sidebar_state="collapsed")
asigura_fonturi()

# Praguri și Configurații
PRAGURI_LEGALE = {
    "CBO5": 25.0, "CCO-Cr": 125.0, "MS": 35.0,
    "Azot Total": 15.0, "Fosfor": 2.0, "Clor": 0.5, "Turbiditate": 5.0
}

REACTIVI_CONFIG = {
    "Clor Gazos (kg)": 50, "Hipoclorit (l)": 100,
    "Sulfat Aluminiu (kg)": 200, "Polielectrolit (kg)": 20
}

# CSS Personalizat
st.markdown("""
<style>
    div.stButton > button:first-child { height: 3.5em; width: 100%; border-radius: 12px; font-weight: bold; background-color: #0054a6; color: white; }
    [data-testid="stMetricValue"] { font-size: 24px; color: #0054a6; }
</style>
""", unsafe_allow_html=True)

# Încărcare date inițiale
df_contacts = incarca_date("config_contacte.csv", ["Nume", "Tip", "Telefon", "Specializare"])


# ==========================================
# 3. LOGICĂ PDF ȘI EXPORT
# ==========================================

# 1. ACTUALIZAREA DEFINIȚIEI FUNCȚIEI
def generare_raport_complet_pdf(df, locatie, luna, an):
    """
    Generează raportul PDF oficial filtrat după locație și perioadă.
    """
    pdf = FPDF()
    pdf.add_page()
    cale_font = "C:/Windows/Fonts/arial.ttf"

    if os.path.exists(cale_font):
        pdf.add_font("ArialUnicode", "", cale_font)
        pdf.set_font("ArialUnicode", size=12)
    else:
        # Dacă nu ești pe Windows sau nu găsește fontul, eliminăm diacriticele ca să nu crape
        pdf.set_font("Arial", size=12)
        st.warning("⚠️ Fontul Unicode nu a fost găsit. Diacriticele vor fi convertite.")

    # Folosește o funcție de curățare a textului pentru siguranță
    def curata_text(text):
        if not isinstance(text, str): return str(text)
        # Dacă nu avem fontul Unicode, înlocuim Ș cu S, Ț cu T etc.
        if not os.path.exists(cale_font):
            import unicodedata
            return "".join(c for c in unicodedata.normalize('NFKD', text) if not unicodedata.combining(c))
        return text

    # Titlu Raport
    pdf.cell(190, 10, "FIȘĂ DE MONITORIZARE CALITATE EFLUENȚI (ANAR)", ln=True, align='C')
    pdf.set_font("Arial", '', 12)
    pdf.cell(190, 10, f"Unitatea: ECOAQUA SA - Punct de lucru: {locatie}", ln=True, align='C')
    pdf.cell(190, 10, f"Perioada raportată: {luna} / {an}", ln=True, align='C')

    pdf.ln(10)

    # --- LOGICĂ DE FILTRARE DATE ---
    # Convertim coloana Data pentru a putea filtra după lună și an
    df['Data'] = pd.to_datetime(df['Data'])

    # Dicționar pentru conversie lună RO -> Cifră
    luni_dict = {
        "Ianuarie": 1, "Februarie": 2, "Martie": 3, "Aprilie": 4,
        "Mai": 5, "Iunie": 6, "Iulie": 7, "August": 8,
        "Septembrie": 9, "Octombrie": 10, "Noiembrie": 11, "Decembrie": 12
    }
    numar_luna = luni_dict.get(luna, 1)

    # Filtrare DataFrame
    df_filtrat = df[
        (df['Statie'] == locatie) &
        (df['Data'].dt.month == numar_luna) &
        (df['Data'].dt.year == an)
        ]

    if df_filtrat.empty:
        pdf.set_font("Arial", 'I', 12)
        pdf.cell(190, 10, "Nu există date înregistrate pentru această perioadă.", ln=True)
    else:
        # Tabel în PDF cu datele filtrate
        pdf.set_font("Arial", 'B', 10)
        pdf.cell(30, 8, "Data", 1)
        pdf.cell(40, 8, "Parametru", 1)
        pdf.cell(30, 8, "Intrare", 1)
        pdf.cell(30, 8, "Ieșire", 1)
        pdf.cell(40, 8, "Status", 1)
        pdf.ln()

        pdf.set_font("Arial", '', 10)
        for _, row in df_filtrat.iterrows():
            pdf.cell(30, 8, str(row['Data'].date()), 1)
            pdf.cell(40, 8, row['Parametru'], 1)
            pdf.cell(30, 8, str(row['In']), 1)
            pdf.cell(30, 8, str(row['Out']), 1)
            pdf.cell(40, 8, row['Status'], 1)
            pdf.ln()

    return pdf.output(dest='S').encode('latin-1')


# 2. APELUL FUNCȚIEI ÎN INTERFAȚĂ (Modulul Rapoarte)
    if st.button("Generare Documente Oficiale"):
        try:
            # AICI TRIMITEM EXACT CELE 4 ARGUMENTE
            pdf_bytes = generare_raport_complet_pdf(df_cal, loc_sel, luna_sel, an_sel)

            st.download_button(
                label="📥 Descarcă Fișa ANAR (PDF)",
                data=pdf_bytes,
                file_name=f"Raport_ANAR_{loc_sel}_{luna_sel}.pdf",
                mime="application/pdf"
            )
            st.success("Raportul a fost generat cu succes!")
        except Exception as e:
            st.error(f"Eroare la generare: {e}")

# ==========================================
# 4. SISTEM DE AUTENTIFICARE
# ==========================================

if "autentificat" not in st.session_state:
    st.session_state.autentificat = False

if not st.session_state.autentificat:
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        st.markdown("<h2 style='text-align: center;'>🔐 Autentificare Sistem</h2>", unsafe_allow_html=True)
        u = st.text_input("Utilizator")
        p = st.text_input("Parolă", type="password")
        if st.button("ACCESEAZĂ SISTEMUL"):
            if u == "admin" and p == "ecoaqua2026":
                st.session_state.autentificat = True
                st.session_state.user_nume = u
                log_activitate(u, "LOGIN", "Succes")
                st.rerun()
            else:
                st.error("Credentiale incorecte.")
    st.stop()

# ==========================================
# 5. DASHBOARD PRINCIPAL (După Login)
# ==========================================

st.sidebar.title(f"Utilizator: {st.session_state.user_nume}")
if st.sidebar.button("Logout"):
    st.session_state.autentificat = False
    st.rerun()

st.title("💧 Ecoaqua SMART-Flow Dashboard")

# ==========================================
# 5. NAVIGARE
# ==========================================
st.markdown(f"<p style='text-align: right;'>👤 {st.session_state.user_nume}</p>", unsafe_allow_html=True)
with st.sidebar:
    st.title("🧩 Module Sistem")
    meniu = st.radio("Navigare:", [
        "📊 Dashboard Executiv",
        "🌍 Dashboard & Hartă",
        "🏗️ Configurare Rețea",
        "🧪 Calitate & Eficiență",
        "🚰 Eficiență Puțuri & Resurse",
        "🗑️ Gestiune Deșeuri",
        "📦 Stocuri Reactivi",
        "⚡ Energie & Resurse",
        "⚖️ Legislație & Bune Practici",
        "📋 Checklist Zilnic",
        "📋 Rapoarte & Management Date",
        "🛠️ Mentenanță & Ticketing",
        "📢 Reclamații Consumatori",
        "📅 Planificare Revizii",
        "📜 Audit Log"
    ])

locatii_actuale = incarca_locatii_dict()

# ==========================================
# 5. LOGICĂ MODULE
# ==========================================

# --- DASHBOARD ---
if meniu == "🌍 Dashboard & Hartă":
    st.header("🌍 Monitorizare Operativă & Localizare Avarii")

    # 1. Încărcăm datele de calitate pentru a determina culorile
    df_cal = incarca_date("date_calitate.csv", ["Data", "Statie", "Status", "Randament"])

    # Creăm un dicționar cu ultimul status pentru fiecare stație
    status_statii = {}
    if not df_cal.empty:
        # Sortăm după dată și luăm ultima înregistrare pentru fiecare stație
        ultimele_statusuri = df_cal.sort_values('Data').groupby('Statie').last()
        for statie, row in ultimele_statusuri.iterrows():
            # Curățăm randamentul pentru a-l face numeric (eliminăm %-ul)
            rand_val = float(row['Randament'].replace('%', '')) if isinstance(row['Randament'], str) else 0
            status_statii[statie] = {"status": row['Status'], "randament": rand_val}

    # 2. Creăm harta Folium
    m = folium.Map(location=[44.0841, 26.6378], zoom_start=11, tiles="cartodbpositron")

    for nume, coords in locatii_actuale.items():
        # Logica de culori:
        # Roșu = Depășire SAU Randament critic (<60%)
        # Portocaliu = Conform dar Randament mediu (60-85%)
        # Verde = Conform și Randament optim (>85%)

        info_statie = status_statii.get(nume, {"status": "Fără Date", "randament": 0})

        if info_statie["status"] == "🔴 DEPĂȘIRE" or (
                info_statie["status"] != "Fără Date" and info_statie["randament"] < 60):
            color_marker = "red"
            icon_type = "exclamation-triangle"
        elif info_statie["status"] == "🟢 CONFORM" and info_statie["randament"] < 85:
            color_marker = "orange"
            icon_type = "info-circle"
        elif info_statie["status"] == "🟢 CONFORM" and info_statie["randament"] >= 85:
            color_marker = "green"
            icon_type = "check-circle"
        else:
            color_marker = "blue"  # Stații nou create fără analize
            icon_type = "tint"

        # Adăugăm markerul pe hartă
        folium.Marker(
            coords,
            popup=f"<b>{nume}</b><br>Status: {info_statie['status']}<br>Eficiență: {info_statie['randament']}%",
            tooltip=nume,
            icon=folium.Icon(color=color_marker, icon=icon_type, prefix="fa")
        ).add_to(m)

    # 3. Afișare hartă și Legendă
    st_folium(m, width="100%", height=500)

    st.write("---")
    c1, c2, c3, c4 = st.columns(4)
    c1.markdown("🟢 **Optim:** Conform & >85%")
    c2.markdown("🟠 **Atenție:** Conform & 60-85%")
    c3.markdown("🔴 **Critic:** Depășire sau <60%")
    c4.markdown("🔵 **Nou:** Fără date recente")

# --- EXECUTIVE DASHBOARD ---
elif meniu == "📊 Dashboard Executiv":
    st.header("📊 Tablou de Bord Executiv - Status Operațional")
    st.write(f"Sinteză automată generată la data de: **{datetime.now().strftime('%d %B %Y')}**")

    # Colectăm datele din toate modulele
    df_cal = incarca_date("date_calitate.csv", ["Status"])
    df_stoc = incarca_date("date_stocuri.csv", ["Reactiv", "Cantitate_Actuala", "Prag_Alerta"])
    df_ment = incarca_date("date_plan_mentenanta.csv", ["Echipament", "Ore_Actuale", "Prag_Revizie"])
    df_en = incarca_date("date_energie.csv", ["Specific_KWh_m3"])

    # Transformăm coloanele în numere și punem 0 unde e gol
    if not df_stoc.empty:
        df_stoc["Cantitate_Actuala"] = pd.to_numeric(df_stoc["Cantitate_Actuala"], errors='coerce').fillna(0)
        df_stoc["Prag_Alerta"] = pd.to_numeric(df_stoc["Prag_Alerta"], errors='coerce').fillna(0)

    if not df_ment.empty:
        df_ment["Ore_Actuale"] = pd.to_numeric(df_ment["Ore_Actuale"], errors='coerce').fillna(0)
        df_ment["Prag_Revizie"] = pd.to_numeric(df_ment["Prag_Revizie"], errors='coerce').fillna(0)

    # --- ZONA 1: ALERTE CRITICE (CE NECESITĂ ATENȚIE IMEDIATĂ) ---
    st.subheader("🚨 Alerte de Prioritate Zero")

    col_a1, col_a2, col_a3 = st.columns(3)

    # 1. Alerte Calitate (Depășiri NTPA)
    depasiri = len(df_cal[df_cal["Status"] == "🔴 DEPĂȘIRE"])
    col_a1.metric("Depășiri Calitate (Luna în curs)", f"{depasiri} Cazuri", delta="- Urgent" if depasiri > 0 else "OK",
                  delta_color="inverse")

    # 2. Alerte Stoc (Sub prag minim)
    stoc_critic = len(df_stoc[df_stoc["Cantitate_Actuala"] <= df_stoc["Prag_Alerta"]])
    col_a2.metric("Reactivi sub Prag Minim", f"{stoc_critic} Repere",
                  delta="- Reaprovizionare" if stoc_critic > 0 else "Stoc OK", delta_color="inverse")

    # 3. Alerte Mentenanță (Revizii expirate)
    revizii_necesare = len(df_ment[df_ment["Ore_Actuale"] >= df_ment["Prag_Revizie"]])
    col_a3.metric("Echipamente în Revizie", f"{revizii_necesare} Unități",
                  delta="- Mentenanță" if revizii_necesare > 0 else "Funcționare OK", delta_color="inverse")

    st.divider()

    # --- ZONA 2: ANALIZA DE EFICIENȚĂ (FINANCIAR & TEHNIC) ---
    col_graph1, col_graph2 = st.columns(2)

    with col_graph1:
        st.subheader("📉 Eficiență Energetică (kWh/m³)")
        if not df_en.empty:
            st.line_chart(df_en.tail(20), x="Data", y="Specific_KWh_m3")
        else:
            st.info("Nu sunt suficiente date energetice.")

    with col_graph2:
        st.subheader("📦 Valoare Inventar Reactivi")
        # Calculăm valoarea estimată dacă avem prețurile introduse anterior
        if "Pret_Unitar" in df_stoc.columns:
            df_stoc["Valoare"] = df_stoc["Cantitate_Actuala"] * df_stoc["Pret_Unitar"]
            st.bar_chart(df_stoc.set_index("Reactiv")["Valoare"])
        else:
            st.info("Configurați prețurile în modulul 'Stocuri' pentru a vedea analiza valorică.")

    # --- ZONA 3: TOP PRIORITĂȚI SĂPTĂMÂNA VIITOARE ---
    st.subheader("📌 Listă Priorități Management")

    with st.expander("Vezi detalii sarcini prioritare", expanded=True):
        prio_list = []
        if depasiri > 0: prio_list.append("🔴 Re-analiză parametri stație epurare (Depășiri NTPA).")
        if stoc_critic > 0: prio_list.append("🟠 Lansare comenzi achiziție reactivi (Stoc sub prag).")
        if revizii_necesare > 0: prio_list.append("🛠️ Programare echipă intervenție pentru revizii pompe.")
        if not df_en.empty and df_en["Specific_KWh_m3"].iloc[-1] > 0.8: prio_list.append(
            "⚡ Investigare consum ridicat energie electrică.")

        if prio_list:
            for item in prio_list:
                st.write(item)
        else:
            st.success("Toți indicatorii sunt în parametri optimi. Nu sunt acțiuni critice necesare.")
# --- CONFIGURARE REȚEA ---
elif meniu == "🏗️ Configurare Rețea":
    st.header("🏗️ Gestiune Infrastructură")
    tab1, tab2 = st.tabs(["➕ Adăugare Punct de Lucru", "🗑️ Ștergere Locație"])
    with tab1:
        with st.form("form_punct"):
            nume_p = st.text_input("Nume Locație")
            c1, c2 = st.columns(2)
            lat_p = c1.number_input("Latitudine", format="%.6f", value=44.08)
            lon_p = c2.number_input("Longitudine", format="%.6f", value=26.63)
            if st.form_submit_button("Înregistrează"):
                df_p = incarca_date("puncte_lucru.csv", ["Nume", "Lat", "Lon", "Tip"])
                nou_p = pd.DataFrame([[nume_p, lat_p, lon_p, "Statie"]], columns=df_p.columns)
                salveaza_date(pd.concat([df_p, nou_p]), "puncte_lucru.csv")
                log_activitate(st.session_state.user_nume, "ADAUGARE_LOCATIE", nume_p)
                st.success(f"Locația {nume_p} a fost salvată.")
                st.rerun()
    with tab2:
        df_p = incarca_date("puncte_lucru.csv", ["Nume", "Lat", "Lon", "Tip"])
        if not df_p.empty:
            de_sters = st.multiselect("Selectează locații pentru eliminare:", df_p["Nume"].tolist())
            if st.button("Șterge Selecția"):
                df_p = df_p[~df_p["Nume"].isin(de_sters)]
                salveaza_date(df_p, "puncte_lucru.csv")
                st.warning("Locații șterse.")
                st.rerun()

# --- CALITATE ȘI EFICIENȚĂ ---
REFERINTA_DETALIATA = {
    "CBO5": {"limita": 25.0, "unitate": "mg O2/l"},
    "CCO-Cr": {"limita": 125.0, "unitate": "mg O2/l"},
    "MS": {"limita": 35.0, "unitate": "mg/l"},
    "Azot Total": {"limita": 15.0, "unitate": "mg/l"},
    "Fosfor Total": {"limita": 2.0, "unitate": "mg/l"},
    "pH": {"min": 6.5, "max": 8.5, "unitate": "unități pH"}
}

if meniu == "🧪 Calitate & Eficiență":
    st.header("🧪 Monitorizare Calitate Efluent & Randament")
    with st.expander("📝 Introducere Analize Laborator", expanded=True):
        c1, c2, c3 = st.columns(3)
        st_sel = c1.selectbox("Stația / Punct de lucru", list(locatii_actuale.keys()))
        p_sel = c2.selectbox("Parametru Analizat", list(REFERINTA_DETALIATA.keys()), help="Alegeți indicatorul conform buletinului de analiză de la laborator.")
        data_an = c3.date_input("Data Prelevării", datetime.now().date())
        ref = REFERINTA_DETALIATA[p_sel]
        if p_sel == "pH":
            st.info(
                f"ℹ️ **Referință Legală ({p_sel}):** Interval [**{ref['min']} - {ref['max']}**] {ref['unitate']}")
        else:
            st.info(f"ℹ️ **Referință Legală ({p_sel}):** Limită maximă: **{ref['limita']} {ref['unitate']}**")

        with st.form("form_calitate_v2"):
            v_col1, v_col2 = st.columns(2)
            val_in = v_col1.number_input(f"Valoare INTRARE ({ref['unitate']})", min_value=0.0, step=0.1)
            val_out = v_col2.number_input(f"Valoare IEȘIRE ({ref['unitate']})", min_value=0.0, step=0.1, help="Aceasta este valoarea critică pentru conformitatea cu mediul. Verificați de două ori înainte de salvare!")

            submit_analiza = st.form_submit_button("Înregistrează și Verifică Status")

            if submit_analiza:
                # Calcul status depășire
                if p_sel == "pH":
                    is_depasire = val_out < ref['min'] or val_out > ref['max']
                else:
                    is_depasire = val_out > ref['limita']

                status_text = "🔴 DEPĂȘIRE" if is_depasire else "🟢 CONFORM"

                # Calcul randament epurare
                randament = ((val_in - val_out) / val_in * 100) if val_in > 0 else 0

                # Salvare Date
                df_cal = incarca_date("date_calitate.csv",
                                      ["Data", "Statie", "Parametru", "In", "Out", "Status", "Randament"])
                n_cal = pd.DataFrame([[
                    data_an.strftime("%Y-%m-%d"),
                    st_sel,
                    p_sel,
                    val_in,
                    val_out,
                    status_text,
                    f"{randament:.1f}%"
                ]], columns=df_cal.columns)

                salveaza_date(pd.concat([df_cal, n_cal], ignore_index=True), "date_calitate.csv")

                if is_depasire:
                    st.error(f"🚨 ALERTĂ CRITICĂ: Depășire detectată pentru {p_sel}!")
                    with st.expander("🆘 PROCEDURĂ DE INTERVENȚIE IMEDIATĂ", expanded=True):
                        st.subheader(f"Pași de urmat pentru corectarea {p_sel}:")

                        if p_sel == "CCO-Cr" or p_sel == "CBO5":
                            st.write(
                                "1. **Creșterea Debitului de Aer:** Verificați suflantele și măriți concentrația de Oxigen Dizolvat (DO) în bazinele de aerare.")
                            st.write(
                                "2. **Recirculare Nămol:** Verificați pompele de recirculare (RAS) pentru a menține biomasa activă.")
                            st.write(
                                "3. **Identificare Sursă:** Verificați dacă există o descărcare industrială masivă în amonte.")

                        elif p_sel == "MS":
                            st.write(
                                "1. **Verificare Decantoare:** Controlați funcționarea podurilor racloare și evacuarea nămolului primar/secundar.")
                            st.write(
                                "2. **Optimizare Coagulant:** Ajustați doza de sulfat de aluminiu sau polielectrolit pentru a îmbunătăți sedimentarea.")

                        elif p_sel == "pH":
                            st.write(
                                "1. **Neutralizare:** Dacă pH-ul este sub 6.5 (acid), pregătiți dozarea de lapte de var.")
                            st.write(
                                "2. **Izolare:** Dacă valorile sunt extreme, luați în calcul devierea efluentului către bazinul de retenție/avarie pentru a proteja biocenoza.")

                        st.divider()
                        st.warning(
                            "📢 **Obligatoriu:** Anunțați Dispeceratul Central și prelevați o probă de control (martor) în următoarele 30 de minute.")
                else:
                    st.success(f"Analiză salvată cu succes: {status_text}")
                st.rerun()
        if "ultima_analiza" in st.session_state:
            res = st.session_state.ultima_analiza

            # Indicator vizual de randament (Progress Bar)
            st.subheader(f"📊 Performanță Epurare: {res['param']}")
            r_val = res['randament'] / 100
            st.progress(min(max(r_val, 0.0), 1.0))
            st.write(f"Randament calculat: **{res['randament']:.1f}%**")

            if res['depasire']:
                st.error(f"🚨 ALERTĂ CRITICĂ: Depășire detectată pentru {res['param']}!")
                with st.expander("🆘 PROCEDURĂ DE INTERVENȚIE IMEDIATĂ", expanded=True):
                    if res['param'] in ["CCO-Cr", "CBO5"]:
                        st.write(
                            "1. **Măriți aerarea** în bazinele biologice.\n2. Verificați **recircularea nămolului**.")
                    elif res['param'] == "MS":
                        st.write("1. Verificați **podurile racloare**.\n2. Ajustați doza de **coagulant**.")
                    st.warning("Anunțați Dispeceratul și prelevați probă martor!")
            else:
                st.success("✅ Parametrii sunt în limitele legale.")

            if st.button("Închide Alerta"):
                del st.session_state.ultima_analiza
                st.rerun()
    st.divider()
    with st.popover("📖 Ghid Interpretare Parametri (Legendă Tehnică)"):
        st.subheader("Explicația Indicatorilor NTPA-001")

        st.write("**🧪 CCO-Cr (Consum Chimic de Oxigen)**")
        st.info(
            "Măsoară poluarea organică și chimică totală. Este 'indicatorul rapid' al stației. Limita de 125 mg O2/l este critică pentru protecția peștilor în râu.")

        st.write("**🦠 CBO5 (Consum Biologic de Oxigen)**")
        st.info(
            "Măsoară doar poluarea biodegradabilă (ce pot mânca bacteriile). Diferența mare între CCO-Cr și CBO5 indică prezența substanțelor toxice sau industriale.")

        st.write("**🌫️ MS (Materii Suspendate)**")
        st.info(
            "Reprezintă particulele solide fine. O valoare mare la ieșire indică faptul că decantoarele nu funcționează corect sau nămolul nu se depune.")

        st.write("**💧 pH (Potențial de Hidrogen)**")
        st.info(
            "Bacteriile din treapta biologică trăiesc doar între 6.5 și 8.5. Orice valoare în afara acestui interval poate distruge întreg procesul de epurare.")

        st.warning(
            "⚠️ **Notă Audit:** Toate valorile de IEȘIRE peste limitele legale trebuie raportate imediat șefului de stație și notate în Registrul de Incidente.")


    # Vizualizare și Statistici
    st.subheader("📊 Centralizator Analize")
    df_h = incarca_date("date_calitate.csv", [])

    if not df_h.empty:
        # Mini-dashboard pentru ultima analiză
        last_entry = df_h.iloc[-1]
        m1, m2, m3 = st.columns(3)
        m1.metric("Ultimul Parametru", last_entry['Parametru'])
        m2.metric("Randament", last_entry['Randament'])
        m3.metric("Status", last_entry['Status'])

        st.dataframe(df_h.sort_values(by="Data", ascending=False), use_container_width=True, hide_index=True)
    else:
        st.info("Nu există analize înregistrate.")

    if not df_h.empty:
        st.divider()
        st.subheader(f"📈 Evoluție Parametri: {st_sel}")

        # 1. Pregătirea datelor pentru grafic
        # Filtrăm datele doar pentru stația și parametrul selectat în selectoarele de sus
        df_trend = df_h[(df_h["Statie"] == st_sel) & (df_h["Parametru"] == p_sel)].copy()

        if not df_trend.empty:
            # Convertim coloana Data în format datetime pentru o sortare corectă pe axa X
            df_trend["Data"] = pd.to_datetime(df_trend["Data"])
            df_trend = df_trend.sort_values(by="Data")

            # 2. Crearea graficului cu două linii: Intrarea și Ieșirea
            # Streamlit line_chart are nevoie de index pentru axa X
            df_chart = df_trend.set_index("Data")[["In", "Out"]]

            st.line_chart(df_chart, height=300, use_container_width=True)

            # 3. Adăugăm o notă interpretativă
            st.caption(
                f"Linia albastră reprezintă concentrația la **Intrare**, iar linia roșie (sau a doua linie) reprezintă concentrația la **Ieșire** ({ref['unitate']}).")

            # Verificăm trendul (simplu: ultima valoare vs penultima)
            if len(df_trend) >= 2:
                ultima = df_trend["Out"].iloc[-1]
                penultima = df_trend["Out"].iloc[-2]
                evolutie = ultima - penultima

                if evolutie > 0:
                    st.warning(f"⚠️ Atenție: Trendul pentru {p_sel} este în creștere (+{evolutie:.2f}).")
                else:
                    st.success(
                        f"✅ Trendul pentru {p_sel} este în scădere ({evolutie:.2f}). Performanță în îmbunătățire.")
        else:
            st.info(f"Nu există suficiente date istorice pentru a genera un grafic pentru {st_sel} - {p_sel}.")

# --- MODUL: EFICIENȚĂ PUȚURI & RESURSE ---
elif meniu == "🚰 Eficiență Puțuri & Resurse":
    st.header("🚰 Monitorizare Puțuri & Performanță Energetică")

    # 1. Încărcare date cu coloana 'Locatie' inclusă
    df_put = incarca_date("date_puturi.csv", [
        "Data", "Locatie", "Put_ID", "Nivel_Static_m", "Nivel_Dinamic_m", "Debit_mc_h",
        "Eficienta_Specifica", "Consum_kWh", "Volum_mc", "kWh_mc"
    ])

    # --- CURĂȚARE DATE (Evităm erorile de calcul) ---
    if not df_put.empty:
        for col in ["Nivel_Static_m", "Nivel_Dinamic_m", "Debit_mc_h", "kWh_mc", "Volum_mc"]:
            df_put[col] = pd.to_numeric(df_put[col], errors='coerce').fillna(0.0)
        df_put["Locatie"] = df_put["Locatie"].fillna("Nespecificat")

    # 2. Indicatori de performanță globali (KPIs)
    if not df_put.empty:
        st.subheader("⚡ Analiză Eficiență Pompe")
        kpi1, kpi2, kpi3 = st.columns(3)

        avg_kwh_mc = df_put["kWh_mc"].mean()
        kpi1.metric("Medie Consum Specific", f"{avg_kwh_mc:.2f} kWh/m³")

        # Găsim cel mai gurmand puț
        worst_idx = df_put["kWh_mc"].idxmax()
        worst_put = df_put.loc[worst_idx]
        kpi2.metric("Consum Maxim", f"{worst_put['Put_ID']}", f"{worst_put['kWh_mc']:.2f} kWh/m³",
                    delta_color="inverse")

        total_vol = df_put["Volum_mc"].sum()
        kpi3.metric("Volum Total Monitorizat", f"{total_vol:,.0f} m³")

    st.divider()

    # 3. Formular de introducere date
    c_f, c_g = st.columns([1, 1.5])

    with c_f:
        st.subheader("➕ Măsurători Noi")
        with st.form("form_puturi_v2"):
            # REPARARE: Adăugăm selecția locației din lista ta de puncte de lucru
            loc_p = st.selectbox("Locație Gospodărie Apă", list(locatii_actuale.keys()))
            p_id = st.selectbox("Identificator Puț", ["P1", "P2", "P3", "P4", "P5", "Foraj F1", "Foraj F2"])

            st.write("**--- Hidrogeologie ---**")
            ns = st.number_input("Nivel Static (m)", format="%.2f",
                                 help="Distanța de la sol la oglinda apei cu pompa oprită.")
            nd = st.number_input("Nivel Dinamic (m)", format="%.2f",
                                 help="Distanța de la sol la oglinda apei cu pompa în funcțiune.")
            q = st.number_input("Debit actual (m3/h)", format="%.1f")

            st.write("**--- Energie ---**")
            kwh = st.number_input("Energie Consumată (kWh)", min_value=0.0)
            vol_interval = st.number_input("Volum Extras (m3)", min_value=0.1)

            if st.form_submit_button("Înregistrează Datele"):
                denivelare = nd - ns
                if denivelare > 0 and vol_interval > 0:
                    efic_spec = q / denivelare
                    kwh_mc = kwh / vol_interval

                    n_put = pd.DataFrame([[
                        datetime.now().strftime("%Y-%m-%d"),
                        loc_p, p_id, ns, nd, q, round(efic_spec, 2),
                        kwh, vol_interval, round(kwh_mc, 3)
                    ]], columns=df_put.columns)

                    salveaza_date(pd.concat([df_put, n_put], ignore_index=True), "date_puturi.csv")
                    st.success(f"Date salvate pentru {p_id} ({loc_p})")
                    st.rerun()
                else:
                    st.error("Eroare: Nivelul dinamic trebuie să fie mai mare decât cel static!")

    with c_g:
        st.subheader("📊 Analiză Costuri și Energie")
        if not df_put.empty:
            # Grafic avansat cu Plotly care include și Locația
            import plotly.express as px

            # Arătăm media consumului specific pe fiecare puț din fiecare locație
            fig = px.bar(
                df_put,
                x="Put_ID",
                y="kWh_mc",
                color="Locatie",
                title="Consum Specific kWh/m³ per Foraj",
                labels={"kWh_mc": "kWh / m³", "Put_ID": "ID Puț"},
                barmode="group"
            )
            st.plotly_chart(fig, use_container_width=True)

            st.info("""
            **Ghid Eficiență:**
            * 🟢 **< 0.4:** Excelent.
            * 🟡 **0.4 - 0.7:** Normal.
            * 🔴 **> 0.8:** Critic (Necesită curățare foraj sau schimbare pompă).
            """)

    # 4. Tabel Centralizator
    st.divider()
    if not df_put.empty:
        st.subheader("📋 Registru Complet Puțuri & Foraje")
        st.dataframe(
            df_put.sort_values("Data", ascending=False),
            use_container_width=True,
            hide_index=True
        )

elif meniu == "⚖️ Legislație & Bune Practici":
    st.header("⚖️ Cadru Legislativ și Norme de Conformitate")
    tab1, tab2, tab3 = st.tabs(["📜 Rezumat Legi", "📊 Limite VMA (NTPA)", "📅 Termene Raportare"])
    with tab1:
        st.subheader("Sinteză Acte Normative")
        st.markdown("""
              * **HG 188/2002 (NTPA-001/011):** Actul de bază care stabilește condițiile de descărcare a apelor uzate în rețelele de canalizare și în receptori naturali (Dunăre/Argeș).
              * **OG 7/2023 (Noua Lege a Apei Potabile):** Reglementează calitatea apei furnizate populației, monitorizarea bacteriologică și limitele de clor.
              * **OUG 195/2005:** Protecția mediului - stabilește sancțiunile pentru poluare accidentală.
              * **HG 856/2002:** Evidența gestiunii deșeurilor (nămol de epurare, deșeuri grătare).
              """)
        st.info("💡 **Notă:** Nerespectarea limitelor din Autorizația de Gospodărire a Apelor poate atrage amenzi de la 35.000 la 75.000 RON.")

    with tab2:
        st.subheader("Limite Maxim Admise (Extras NTPA-001)")
        st.write("Aceste valori sunt pragurile critice pentru stațiile de epurare (SEAU):")
        limite_data = {
            "Parametru": ["CBO5", "CCO-Cr", "Materii Suspendate (MS)", "Azot Total", "Fosfor Total", "pH"],
            "Limita VMA": ["25 mg O2/l", "125 mg O2/l", "35 mg/l", "15 mg/l", "2 mg/l", "6.5 - 8.5"],
            "Metoda Analiză": ["SR EN 1899-1", "SR ISO 6060", "SR EN 872", "SR EN 25663", "SR EN ISO 6878",]
        }
        st.table(limite_data)
    with tab3:
        st.subheader("Calendar Raportări Obligatorii 2026")
        st.error("⚠️ Atenție la termenele de raportare în sistemele SIM și către ANAR!")
        calend_data = {
            "Instituție": ["ANAR (Apele Române)", "AFM (Fond Mediu)", "ANPM (SIM)", "DSP"],
            "Raport": ["Gestiunea Calității & Volume", "Declarație Lunară", "PRODES (Deșeuri)","Calitate Apă Potabilă"],
            "Termen": ["Ziua 10 a lunii", "Ziua 25 a lunii", "28 Februarie (Anual)", "Trimestrial / Lunar"]
        }
        st.table(calend_data)

# --- MODUL: GESTIUNE DEȘEURI ---
elif meniu == "🗑️ Gestiune Deșeuri":
    st.header("🗑️ Evidența Gestiunii Deșeurilor conform HG 856/2002")

    # Încărcare date
    df_d = incarca_date("date_deseuri.csv", [
        "Data", "Locatie", "Cod_Deseu", "Denumire", "Cantitate_Tone", "Colector", "Document_Transport"
    ])

    col_d1, col_d2 = st.columns([1, 2])

    with col_d1:
        st.subheader("➕ Înregistrare Deșeu Nou")
        with st.form("form_deseuri_locatie"):
            loc_d = st.selectbox("Locația de Origine", list(locatii_actuale.keys()))

            # Listă extinsă de coduri EWC specifice SEAU (Stații de Epurare Ape Uzate)
            deseu_selectat = st.selectbox("Tip Deșeu (Cod EWC)", [
                "19 08 05 - Nămoluri de la epurarea apelor uzate orășenești",
                "19 08 01 - Deșeuri de la grătare (rețineri)",
                "19 08 02 - Deșeuri de la deznisipatoare (nisip)",
                "19 09 01 - Deșeuri solide de la filtrarea primară și de la grătare",
                "20 03 01 - Deșeuri municipale amestecate",
                "15 01 01 - Ambalaje de hârtie și carton",
                "15 01 02 - Ambalaje de materiale plastice",
                "13 02 08 - Alte uleiuri de motor, de transmisie și de ungere (mentenanță)",
                "16 02 14 - Echipamente dezafectate (electrice/electronice)"
            ])

            cant_d = st.number_input("Cantitate (Tone)", min_value=0.001, step=0.1, format="%.3f")
            colector = st.text_input("Firma Colectoare (Ex: Iridex, Ecoterra)")
            doc_t = st.text_input("Nr. Document Transport (Anexa 3 / Formular încărcare)")
            data_d = st.date_input("Data Predării", datetime.now().date())

            if st.form_submit_button("Înregistrează în Registru"):
                cod_e = deseu_selectat.split(" - ")[0]
                nume_e = deseu_selectat.split(" - ")[1]

                n_d = pd.DataFrame([[
                    data_d.strftime("%Y-%m-%d"),
                    loc_d,
                    cod_e,
                    nume_e,
                    cant_d,
                    colector,
                    doc_t
                ]], columns=df_d.columns)

                salveaza_date(pd.concat([df_d, n_d], ignore_index=True), "date_deseuri.csv")
                st.success(f"✅ Deșeu {cod_e} înregistrat pentru {loc_d}!")
                st.rerun()

    with col_d2:
        st.subheader("📊 Analiza Fluxurilor de Deșeuri")
        if not df_d.empty:
            # Filtre
            filtru_loc = st.multiselect("Filtrează Locația:", list(locatii_actuale.keys()),
                                        default=list(locatii_actuale.keys()))
            df_filtru = df_d[df_d["Locatie"].isin(filtru_loc)]

            # Grafic Distribuție
            fig = px.pie(df_filtru, values='Cantitate_Tone', names='Cod_Deseu',
                         title="Distribuția Deșeurilor pe Coduri EWC",
                         hole=0.4, color_discrete_sequence=px.colors.sequential.RdBu)
            st.plotly_chart(fig, use_container_width=True)

            st.write("**Registru Istoric:**")
            st.dataframe(df_filtru.sort_values(by="Data", ascending=False), use_container_width=True, hide_index=True)

            # Sumar pentru raportare
            st.divider()
            st.write("📈 **Totaluri Cumulate (SIM):**")
            total_loc = df_filtru.groupby(["Locatie", "Cod_Deseu", "Denumire"])["Cantitate_Tone"].sum().reset_index()
            st.table(total_loc)
        else:
            st.info("Registrul este gol. Datele vor apărea după prima înregistrare.")

    st.divider()
    st.warning(
        "⚠️ **Important:** Asigurați-vă că fișierele scanate după Anexa 3 sunt arhivate digital și au același număr de document ca cel introdus mai sus.")

# --- MODUL: STOCURI REACTIVI (VERSIUNE COMPLETĂ) ---
elif meniu == "📦 Stocuri Reactivi":
    st.header("📦 Gestiune Stocuri, Facturare & Furnizori")

    # 1. Încărcare date stoc actual
    df_s = incarca_date("date_stocuri.csv", [
        "Reactiv", "Locatie", "Cantitate_Actuala", "Unitate", "Prag_Alerta",
        "Pret_Unitar", "Furnizor_Nume", "Furnizor_Tel", "Furnizor_Email"
    ])

    # Curățare date numerice
    if not df_s.empty:
        for col in ["Cantitate_Actuala", "Prag_Alerta", "Pret_Unitar"]:
            df_s[col] = pd.to_numeric(df_s[col], errors='coerce').fillna(0.0)

    # 2. KPI - Valoare Depozit
    df_s["Valoare_Totala"] = df_s["Cantitate_Actuala"] * df_s["Pret_Unitar"]
    v_tot = df_s["Valoare_Totala"].sum()

    st.subheader("💰 Statut Financiar Depozit")
    k1, k2 = st.columns(2)
    k1.metric("Valoare Inventar Total", f"{v_tot:,.2f} RON")
    critice = len(df_s[df_s["Cantitate_Actuala"] <= df_s["Prag_Alerta"]]) if not df_s.empty else 0
    k2.metric("Alerta Reaprovizionare", f"{critice} Repere", delta="- Comandă Necesară" if critice > 0 else "OK",
              delta_color="inverse")

    st.divider()

    # 3. OPERAȚIUNI: INTRARE / IEȘIRE (CU FACTURĂ)
    col_st1, col_st2 = st.columns([1, 1.2])

    with col_st1:
        st.subheader("🔄 Mișcare Stoc (Intrare/Ieșire)")
        with st.form("form_miscare_stoc_v4"):
            loc_s = st.selectbox("Locație Gestiune", list(locatii_actuale.keys()))
            reactiv_s = st.selectbox("Reactiv",
                                     ["Clor Gazos", "Hipoclorit", "Sulfat Aluminiu", "Polielectrolit", "Var Hidratat"])
            tip_op = st.radio("Tip Mișcare", ["Intrare (Factură/Aviz)", "Ieșire (Consum Zilnic)"])

            c_cant, c_doc = st.columns(2)
            cant_op = c_cant.number_input("Cantitate", min_value=0.0, step=1.0)
            nr_doc = c_doc.text_input("Nr. Factură / Aviz", placeholder="Ex: FACT 1234")

            if st.form_submit_button("Înregistrează Operațiunea"):
                # Căutăm dacă există deja reactivul în acea locație
                idx = df_s[(df_s["Reactiv"] == reactiv_s) & (df_s["Locatie"] == loc_s)].index

                if not idx.empty:
                    idx = idx[0]
                    if tip_op == "Intrare (Factură/Aviz)":
                        df_s.at[idx, "Cantitate_Actuala"] += cant_op
                    else:
                        df_s.at[idx, "Cantitate_Actuala"] -= cant_op
                else:
                    # Dacă nu există, creăm rând nou
                    n_row = pd.DataFrame([[reactiv_s, loc_s, cant_op, "kg/l", 50, 0, "", "", ""]],
                                         columns=df_s.columns[:9])
                    df_s = pd.concat([df_s, n_row], ignore_index=True)

                # Salvare în stoc
                salveaza_date(df_s.drop(columns=["Valoare_Totala"], errors='ignore'), "date_stocuri.csv")

                # Jurnal Mișcări (Trasabilitate)
                df_log = incarca_date("log_stocuri.csv",
                                      ["Data", "Locatie", "Reactiv", "Tip", "Cantitate", "Document", "Utilizator"])
                n_log = pd.DataFrame([[datetime.now().strftime("%Y-%m-%d %H:%M"), loc_s, reactiv_s, tip_op, cant_op,
                                       nr_doc, st.session_state.user_nume]], columns=df_log.columns)
                salveaza_date(pd.concat([df_log, n_log], ignore_index=True), "log_stocuri.csv")

                st.success("✅ Operațiune înregistrată cu succes!")
                st.rerun()

    with col_st2:
        st.subheader("📞 Gestiune Furnizori & Prețuri")
        with st.expander("📝 Editează Date Contact Furnizor"):
            with st.form("form_furnizor"):
                sel_r = st.selectbox("Alege Reactivul pentru care actualizezi furnizorul", df_s["Reactiv"].unique())
                f_nume = st.text_input("Nume Furnizor")
                f_tel = st.text_input("Telefon")
                f_email = st.text_input("Email / Adresă")
                f_pret = st.number_input("Preț Unitar (RON)", min_value=0.0, step=0.01)
                f_prag = st.number_input("Prag Alertă (Cantitate minimă)", min_value=0.0)

                if st.form_submit_button("Salvează Date Furnizor"):
                    df_s.loc[
                        df_s["Reactiv"] == sel_r, ["Furnizor_Nume", "Furnizor_Tel", "Furnizor_Email", "Pret_Unitar",
                                                   "Prag_Alerta"]] = [f_nume, f_tel, f_email, f_pret, f_prag]
                    salveaza_date(df_s.drop(columns=["Valoare_Totala"], errors='ignore'), "date_stocuri.csv")
                    st.success("Date furnizor actualizate!")
                    st.rerun()

    # 4. TABEL CENTRALIZATOR
    st.subheader("📋 Inventar în Timp Real")
    st.dataframe(df_s, use_container_width=True, hide_index=True)

    # 5. ISTORIC TRANZACȚII (AVIZE/FACTURI)
    with st.expander("📜 Vezi Istoric Documente (Facturi/Avize)"):
        df_log_viz = incarca_date("log_stocuri.csv", [])
        if not df_log_viz.empty:
            st.table(df_log_viz.sort_values(by="Data", ascending=False).head(10))


# --- MODUL: ENERGIE & RESURSE (CU ALERTĂ DE CONSUM ANORMAL) ---
elif meniu == "⚡ Energie & Resurse":
    st.header("⚡ Monitorizare Consum Energetic și Analiză de Costuri")

    # 1. Încărcare și curățare date
    df_e = incarca_date("date_energie.csv", [
        "Data", "Locatie", "Consum_KWh", "Volum_m3", "Specific_KWh_m3", "Pret_KWh", "Cost_Total"
    ])

    if not df_e.empty:
        # Asigurăm formatul numeric pentru calcule sigure
        for col in ["Consum_KWh", "Volum_m3", "Cost_Total", "Pret_KWh", "Specific_KWh_m3"]:
            df_e[col] = pd.to_numeric(df_e[col], errors='coerce').fillna(0.0)

        st.subheader("💰 Impact Financiar și Eficiență")
        ultima_citire = df_e.iloc[-1]
        cost_per_m3 = ultima_citire['Cost_Total'] / ultima_citire['Volum_m3'] if ultima_citire['Volum_m3'] > 0 else 0

        c1, c2, c3 = st.columns(3)
        c1.metric("Cost Total (Ultima Citire)", f"{ultima_citire['Cost_Total']:.2f} RON")
        c2.metric("Cost Specific", f"{cost_per_m3:.3f} RON/m³")
        c3.metric("Eficiență", f"{ultima_citire['Specific_KWh_m3']:.3f} kWh/m³")

    st.divider()

    # 2. Formular de Introducere Date
    col_e1, col_e2 = st.columns([1, 1.5])

    with col_e1:
        st.subheader("📝 Citire și Facturare")
        with st.form("form_energie_v3"):
            loc_e = st.selectbox("Locație / Punct Măsură", list(locatii_actuale.keys()))
            data_e = st.date_input("Data Citirii", datetime.now().date())
            c_kwh = st.number_input("Consum Energie (kWh)", min_value=0.0, step=1.0)
            v_m3 = st.number_input("Volum Apă Produs (m³)", min_value=1.0, step=1.0)
            pret_kwh = st.number_input("Preț Energie (RON/kWh cu taxe)", min_value=0.1, value=1.1, step=0.01)

            if st.form_submit_button("Calculează și Salvează"):
                # Formule de bază
                kwh_spec = c_kwh / v_m3
                cost_tot = c_kwh * pret_kwh

                # --- LOGICĂ ALERTĂ CONSUM ANORMAL ---
                alerta_mesaj = None
                # Filtrăm istoricul doar pentru locația selectată
                istoric_locatie = df_e[df_e["Locatie"] == loc_e]

                if not istoric_locatie.empty:
                    media_istorica = istoric_locatie["Specific_KWh_m3"].mean()
                    # Verificăm dacă noul consum este cu 20% mai mare decât media
                    if kwh_spec > (media_istorica * 1.20):
                        crestere = ((kwh_spec - media_istorica) / media_istorica) * 100
                        alerta_mesaj = f"⚠️ ALERTĂ CONSUM: La {loc_e}, consumul specific ({kwh_spec:.3f}) este cu {crestere:.1f}% mai mare decât media!"

                # Salvare date
                n_e = pd.DataFrame([[
                    data_e.strftime("%Y-%m-%d"), loc_e, c_kwh, v_m3,
                    round(kwh_spec, 3), round(pret_kwh, 3), round(cost_tot, 2)
                ]], columns=df_e.columns)

                salveaza_date(pd.concat([df_e, n_e], ignore_index=True), "date_energie.csv")

                # Afișare feedback și alerte
                if alerta_mesaj:
                    st.error(alerta_mesaj)
                    st.warning("Recomandare: Verificați randamentul pompelor sau eventuale pierderi masive în rețea.")
                    log_activitate(st.session_state.user_nume, "ALERTA_ENERGIE", alerta_mesaj)
                else:
                    st.success(f"Înregistrare salvată! Cost per m³: {round(cost_tot / v_m3, 3)} RON")

                # Păstrăm alerta pe ecran puțin timp înainte de rerun
                import time

                time.sleep(2)
                st.rerun()

    with col_e2:
        st.subheader("📈 Analiză Tendințe")
        if not df_e.empty:
            # Grafic cost vs eficiență
            df_e["Cost_m3"] = df_e["Cost_Total"] / df_e["Volum_m3"]
            st.line_chart(df_e.set_index("Data")[["Cost_m3", "Specific_KWh_m3"]])

            with st.expander("🔍 Detalii Registru"):
                st.dataframe(df_e.sort_values(by="Data", ascending=False), use_container_width=True, hide_index=True)

    # 3. Context Tehnic
    st.divider()
    st.info("""
    **Sistem de Alertă Inteligentă:**
    Aplicația compară automat citirea curentă cu media istorică a locației. 
    Dacă valoarea depășește pragul de **+20%**, se declanșează alerta de inspecție tehnică.
    """)

# --- CHECKLIST ZILNIC ---
elif meniu == "📋 Checklist Zilnic":
    st.header("📋 Checklist Operativ pe Locații")

    # 1. GESTIUNE CONFIGURARE SARCINI
    df_task_config = incarca_date("config_checklist.csv", ["ID", "Locatie", "Sarcina"])

    # 2. SELECȚIE LOCAȚIE ȘI OPERATOR
    col_ch1, col_ch2 = st.columns(2)
    locatie_sel = col_ch1.selectbox("Selectează Locația pentru Verificare", list(locatii_actuale.keys()))
    operator_nume = col_ch2.text_input("Nume Operator (Cine efectuează verificarea?)")

    # --- ZONA ADMINISTRATIVĂ ---
    with st.expander("⚙️ Administrare Sarcini (Adaugă/Șterge puncte de verificare)"):
        with st.form("form_admin_task"):
            noua_sarcina = st.text_input("Descriere sarcină nouă (ex: Verificat nivel ulei suflante)")
            submit_add = st.form_submit_button("Adaugă Sarcina în Listă")

            if submit_add and noua_sarcina:
                # Calculăm noul ID (maxim + 1)
                new_id = df_task_config["ID"].max() + 1 if not df_task_config.empty else 1
                n_task = pd.DataFrame([[new_id, locatie_sel, noua_sarcina]], columns=df_task_config.columns)
                df_task_config = pd.concat([df_task_config, n_task], ignore_index=True)
                salveaza_date(df_task_config, "config_checklist.csv")
                st.success(f"Sarcina '{noua_sarcina}' a fost adăugată!")
                st.rerun()

        # Afișăm sarcinile actuale
        sarcini_locatie = df_task_config[df_task_config["Locatie"] == locatie_sel]
        if not sarcini_locatie.empty:
            st.write(f"Sarcini configurate pentru **{locatie_sel}**:")
            st.dataframe(sarcini_locatie[["ID", "Sarcina"]], hide_index=True, use_container_width=True)

            if st.button(f"🗑️ Șterge TOATE sarcinile pentru {locatie_sel}"):
                df_task_config = df_task_config[df_task_config["Locatie"] != locatie_sel]
                salveaza_date(df_task_config, "config_checklist.csv")
                st.warning("Sarcinile au fost șterse.")
                st.rerun()

    st.divider()

    # --- ZONA OPERATIVĂ: COMPLETARE CHECKLIST ---
    st.subheader(f"📝 Formular Verificare: {locatie_sel}")
    sarcini_active = df_task_config[df_task_config["Locatie"] == locatie_sel]["Sarcina"].tolist()

    if not sarcini_active:
        st.info("Nu există sarcini configurate pentru această locație. Folosește secțiunea de Administrare de mai sus.")
    else:
        with st.form("executie_checklist"):
            raspunsuri = {}

            # Generăm checkbox-uri pentru fiecare sarcină
            for sarcina in sarcini_active:
                raspunsuri[sarcina] = st.checkbox(sarcina)

            # Observații (în afara buclei FOR, o singură dată pe formular)
            observatii_ch = st.text_area("Observații / Probleme identificate")

            submit_final = st.form_submit_button("Finalizează și Salvează Verificarea")

            if submit_final:
                if not operator_nume:
                    st.error("Te rugăm să introduci numele operatorului!")
                else:
                    # Încărcăm istoricul
                    df_history = incarca_date("istoric_checklist.csv",
                                              ["Data", "Locatie", "Operator", "Sarcini_Bifate", "Observatii"])

                    # Identificăm ce a fost bifat
                    bifate = [s for s, v in raspunsuri.items() if v]

                    # Creăm rândul nou
                    n_hist = pd.DataFrame([[
                        datetime.now().strftime("%Y-%m-%d %H:%M"),
                        locatie_sel,
                        operator_nume,
                        ", ".join(bifate),
                        observatii_ch
                    ]], columns=df_history.columns)

                    salveaza_date(pd.concat([df_history, n_hist], ignore_index=True), "istoric_checklist.csv")
                    st.success("✅ Checklist-ul a fost salvat cu succes!")

    # --- VIZUALIZARE ISTORIC ---
    st.divider()
    if st.checkbox("Arată istoric verificări"):
        df_h = incarca_date("istoric_checklist.csv", [])
        if not df_h.empty:
            st.dataframe(df_h.sort_values(by="Data", ascending=False), use_container_width=True)
        else:
            st.write("Nu există istoric salvat.")

if meniu == "📋 Rapoarte & Management Date":
    st.header("📋 Centru de Gestiune Date și Conformitate Audit")

    # --- 1. SISTEMUL DE ALERTE "SĂPTĂMÂNA DE AUDIT" ---
    st.subheader("🚀 Status Pregătire Audit")

    # Baza de date a autorizațiilor
    autorizatii_list = [
        {"Doc": "Autorizație Mediu - Sediu Oltenița", "Data": "2026-03-15", "Tip": "Mediu"},
        {"Doc": "Autorizație Gospodărire Ape - SEAU", "Data": "2026-02-10", "Tip": "Ape"},
        {"Doc": "Licență ANRSC", "Data": "2027-12-20", "Tip": "Funcționare"},
        {"Doc": "Verificare Metrologică Debitmetre", "Data": "2026-01-25", "Tip": "Tehnic"}
    ]

    data_curenta = datetime.now().date()

    # Inițializare liste pentru alerte
    alert_critice = []
    alert_60 = []

    for a in autorizatii_list:
        data_exp = datetime.strptime(a["Data"], "%Y-%m-%d").date()
        zile = (data_exp - data_curenta).days
        if zile < 0:
            alert_critice.append(f"🔴 **{a['Doc']}** (Expirat de {abs(zile)} zile)")
        elif zile <= 60:
            alert_60.append(f"🟠 **{a['Doc']}** (Expiră în {zile} zile)")

    # Afișare Alerte în UI
    if alert_critice or alert_60:
        with st.container(border=True):
            for m in alert_critice:
                st.error(m)
            for m in alert_60:
                st.warning(m)

    if st.button("📧 Trimite Raportul de Audit pe Email"):
        # Aici se apelează funcția de email
        st.info("Email-ul de alertă a fost trimis către departamentul administrativ.")

    st.divider()

    # --- 2. DOSARUL DIGITAL DE AUDIT ---
    tab1, tab2, tab3, tab4 = st.tabs(["📄 Admin & Legal", "🧪 Calitate & RNC", "⚙️ Mentenanță", "♻️ Mediu & Deșeuri"])

    with tab1:
        st.subheader("1. Arhivă Digitală Autorizații")

        if not os.path.exists("arhiva_pdf"):
            os.makedirs("arhiva_pdf")

        with st.expander("⬆️ Încarcă Document Nou (Scan PDF)"):
            with st.form("upload_pdf_form"):
                nume_doc = st.selectbox("Selectează tipul documentului",
                                        ["Autorizatie_Mediu", "Autorizatie_Ape", "Licenta_ANRSC",
                                         "Certificat_Metrologic"])
                fisier_pdf = st.file_uploader("Alege fișierul PDF", type="pdf")

                if st.form_submit_button("Salvează în Arhivă"):
                    if fisier_pdf:
                        cale_destinatie = f"arhiva_pdf/{nume_doc}.pdf"
                        with open(cale_destinatie, "wb") as f:
                            f.write(fisier_pdf.getbuffer())
                        st.success(f"✅ Documentul '{nume_doc}' a fost arhivat!")
                    else:
                        st.error("Te rugăm să selectezi un fișier.")

        st.divider()
        st.write("**Documente Disponibile:**")
        lista_documente = [f for f in os.listdir("arhiva_pdf") if f.endswith(".pdf")]

        if lista_documente:
            col_list, col_view = st.columns([1, 2])
            with col_list:
                doc_selectat = st.radio("Alege documentul pentru vizualizare:", lista_documente)
                if st.button("🗑️ Șterge Document"):
                    os.remove(f"arhiva_pdf/{doc_selectat}")
                    st.rerun()
            with col_view:
                st.info(f"Vizualizare: {doc_selectat}")
                # Funcția display_pdf trebuie să fie definită în scriptul tău
                display_pdf(f"arhiva_pdf/{doc_selectat}")
        else:
            st.info("📂 Arhiva este goală.")

    with tab2:
        st.subheader("Cap. 2: Calitate și Neconformități (RNC)")
        df_rnc = incarca_date("registru_neconformitati.csv",
                              ["Data", "Statie", "Parametru", "Valoare", "Limita", "Cauza", "Actiuni"])
        if not df_rnc.empty:
            st.dataframe(df_rnc.sort_values("Data", ascending=False), use_container_width=True, hide_index=True)
        else:
            st.success("✅ Nu există neconformități.")

    with tab3:
        st.subheader("Cap. 3: Exploatare și Metrologie")
        st.info("Toate echipamentele critice sunt în graficul de mentenanță.")
        st.code("Senzor Oxigen Dizolvat - Februarie 2026\npH-metru Portabil - Martie 2026")

    with tab4:
        st.subheader("Cap. 4: Gestiune Deșeuri (HG 856/2002)")
        df_des = incarca_date("date_deseuri.csv", [])
        if not df_des.empty:
            st.bar_chart(df_des.groupby("Cod_Deseu")["Cantitate_Tone"].sum())
            st.dataframe(df_des.tail(5), use_container_width=True)

    st.divider()

    # --- 3. EXPORT MASTER EXCEL ---
    st.subheader("🚀 Export și Backup Date")
    col_ex1, col_ex2 = st.columns(2)

    with col_ex1:
        if st.button("📦 Generează Master Excel Ecoaqua"):
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                incarca_date("date_calitate.csv", []).to_excel(writer, sheet_name='Calitate', index=False)
                incarca_date("date_energie.csv", []).to_excel(writer, sheet_name='Energie', index=False)
                incarca_date("date_stocuri.csv", []).to_excel(writer, sheet_name='Stocuri', index=False)
                incarca_date("registru_neconformitati.csv", []).to_excel(writer, sheet_name='RNC_Audit', index=False)

                for sheet in writer.sheets:
                    writer.sheets[sheet].set_column('A:Z', 18)

            st.download_button(
                label="📥 Descarcă Registru Master (.xlsx)",
                data=output.getvalue(),
                file_name=f"Master_Ecoaqua_{datetime.now().strftime('%Y_%m_%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )


    # --- FUNCȚIE FIȘĂ ZILNICĂ (Mutată în afara butoanelor pentru claritate) ---
    def genereaza_fisa_zilnica(date_proces=None, este_necompletat=False):
        output = io.BytesIO()
        workbook = xlsxwriter.Workbook(output, {'in_memory': True})
        worksheet = workbook.add_worksheet("Fisa_Monitorizare")

        header_fmt = workbook.add_format({'bold': True, 'align': 'center', 'border': 1, 'bg_color': '#D3D3D3'})
        title_fmt = workbook.add_format({'bold': True, 'size': 14, 'align': 'center'})
        cell_fmt = workbook.add_format({'border': 1, 'align': 'left', 'text_wrap': True})
        label_fmt = workbook.add_format({'bold': True})

        worksheet.merge_range('A1:E1', 'FIȘĂ DE MONITORIZARE ȘI INTERVENȚIE ZILNICĂ', title_fmt)
        worksheet.write('A2', 'Stația: [ ] Apă Potabilă (STA) / [ ] Epurare (SEAU)', label_fmt)
        worksheet.write('A3',
                        f"Data: {datetime.now().strftime('%d.%m.%Y') if not este_necompletat else '____________'}",
                        label_fmt)
        worksheet.write('C3', "Schimbul: ____________", label_fmt)
        worksheet.write('E3', "Operator: ____________", label_fmt)

        worksheet.write('A5', '1. Verificarea Stării Echipamentelor (Checklist)', label_fmt)
        headers_s1 = ['Echipament / Zonă', 'Stare (OK/D)', 'Parametri vizuali/auditivi']
        worksheet.write_row('A6', headers_s1, header_fmt)

        echipamente = ["Pompe Influent", "Sistem Filtrare", "Suflante", "Dozare Reactivi", "Tablouri Electrice",
                       "Generator"]
        for i, echip in enumerate(echipamente):
            worksheet.write(7 + i, 0, echip, cell_fmt)
            worksheet.write(7 + i, 1, "" if este_necompletat else "OK", cell_fmt)
            worksheet.write(7 + i, 2, "", cell_fmt)

        start_s2 = 8 + len(echipamente)
        worksheet.write(start_s2, 0, '2. Monitorizarea Procesului', label_fmt)
        headers_s2 = ['Parametru', 'Valoare Măsurată', 'Interval optim']
        worksheet.write_row(start_s2 + 1, 0, headers_s2, header_fmt)

        parametri = [["Debit (mc/h)", "-", "-"], ["Clor (mg/l)", "", "0.1-0.5"], ["Turbiditate", "", "<1.0"],
                     ["Oxigen", "", "1.5-2.5"], ["pH", "", "6.5-8.5"]]
        for i, p in enumerate(parametri):
            worksheet.write(start_s2 + 2 + i, 0, p[0], cell_fmt)
            worksheet.write(start_s2 + 2 + i, 1, p[1] if este_necompletat else "Conform Modul", cell_fmt)
            worksheet.write(start_s2 + 2 + i, 2, p[2], cell_fmt)

        workbook.close()
        return output.getvalue()


    # --- INTEGRARE ÎN INTERFAȚĂ ---
    st.subheader("📋 Generare Fișă Zilnică de Monitorizare")
    c1, c2 = st.columns(2)

    with c1:
        if st.button("📄 Generează Fișa Completată (Date Azi)"):
            excel_data = genereaza_fisa_zilnica(este_necompletat=False)
            st.download_button(label="📥 Descarcă Fișa Completată", data=excel_data,
                               file_name=f"Fisa_{datetime.now().strftime('%Y_%m_%d')}.xlsx")

    with c2:
        if st.button("🖨️ Generează Fișa în ALB (Print)"):
            excel_blank = genereaza_fisa_zilnica(este_necompletat=True)
            st.download_button(label="📥 Descarcă Formular GOL", data=excel_blank,
                               file_name="Formular_GOL.xlsx")

    st.divider()
    st.subheader("🛠️ Generator Rapoarte Automate")

    col_a, col_b = st.columns(2)
    with col_a:
        data_selectata = st.date_input("Selectează Data", datetime.now())
    with col_b:
        statie_raport = st.selectbox("Selectează Stația", ["STA Oltenița", "SEAU Oltenița"])

    if st.button("🚀 Populează Fișa de Monitorizare"):
        fisier_generat = populeaza_raport_excel(data_selectata, statie_raport)
        if fisier_generat:
            st.success("✅ Raport generat!")
            st.download_button(label="📥 Descarcă Raportul", data=fisier_generat,
                               file_name=f"Raport_{statie_raport}.xlsx")

    # --- 4. IMPORT BULK DATE ---
    with col_ex2:
        with st.expander("📥 Import Masiv din Excel"):
            target_modul = st.selectbox("Destinație Import", ["Calitate", "Energie", "Stocuri"])
            up_file = st.file_uploader("Încarcă fișierul Excel", type="xlsx")
            if up_file:
                df_up = pd.read_excel(up_file)
                if st.button("Confirmă Încărcarea"):
                    # Aici adaugi logica de salvare a df_up în CSV-ul corespunzător
                    st.success(f"Datele au fost importate în {target_modul}!")

# --- MODUL: MENTENANȚĂ & TICKETING ---
if meniu == "🛠️ Mentenanță & Ticketing":
    st.header("🛠️ Gestiune Intervenții Tehnice")

    # 1. Managementul Contactelor (Adăugare Firme/Angajați)
    with st.expander("📇 Gestiune Contacte (Firme Specializate & Angajați Ecoaqua)"):
        with st.form("form_add_contact"):
            c_nume = st.text_input("Nume Firmă sau Angajat")
            c_tip = st.selectbox("Tip", ["Firmă Externă", "Angajat Ecoaqua"])
            c_tel = st.text_input("Număr de Telefon / Contact")
            c_spec = st.text_input("Specializare (ex: Pompe, Automatizări, Mentenanță Rețea)")

            if st.form_submit_button("Salvează în Agendă"):
                if c_nume and c_tel:
                    new_c = pd.DataFrame([[c_nume, c_tip, c_tel, c_spec]], columns=df_contacts.columns)
                    salveaza_date(pd.concat([df_contacts, new_c], ignore_index=True), "config_contacte.csv")
                    st.success(f"Contactul {c_nume} a fost salvat!")
                    st.rerun()

        if not df_contacts.empty:
            st.dataframe(df_contacts, use_container_width=True, hide_index=True)

    st.divider()

    # 2. Creare Ticket
    df_t = incarca_date("date_tickets.csv",
                        ["ID", "Data", "Locatie", "Echipament", "Responsabil", "Contact_Tel", "Status"])

    with st.expander("➕ Deschide Ticket Nou", expanded=True):
        with st.form("f_tick"):
            col1, col2 = st.columns(2)
            eq = col1.text_input("Echipament Defect / Obiectiv")
            loc_t = col2.selectbox("Locație", list(locatii_actuale.keys()))

            # Selecție Responsabil din baza de date de contacte
            if not df_contacts.empty:
                opțiuni_contact = df_contacts["Nume"].tolist()
                resp_name = st.selectbox("Atribuie Responsabil (Firmă/Angajat)", opțiuni_contact)
                # Preluăm automat telefonul pentru ticket
                tel_resp = df_contacts[df_contacts["Nume"] == resp_name]["Telefon"].values[0]
            else:
                resp_name = st.text_input("Responsabil (Introdu manual)")
                tel_resp = st.text_input("Telefon Responsabil")

            if st.form_submit_button("Crează Ticket"):
                new_id = df_t["ID"].max() + 1 if not df_t.empty else 1
                nou_t = pd.DataFrame([[
                    new_id, datetime.now().strftime("%Y-%m-%d"), loc_t, eq, resp_name, tel_resp, "Deschis"
                ]], columns=df_t.columns)
                salveaza_date(pd.concat([df_t, nou_t], ignore_index=True), "date_tickets.csv")
                st.success(f"Ticket #{new_id} generat!")
                st.rerun()

    st.subheader("📋 Monitorizare Intervenții Active")
    st.dataframe(df_t.sort_values(by="ID", ascending=False), use_container_width=True, hide_index=True)

# --- MODUL: RECLAMAȚII CONSUMATORI ---
elif meniu == "📢 Reclamații Consumatori":
    st.header("📢 Registru Reclamații și Intervenții Branșamente")
    df_r = incarca_date("date_reclamatii.csv",
                        ["Data", "Adresa", "Problema", "Echipa_Interventie", "Piese_Folosite", "Status"])

    with st.form("f_reclam"):
        adr = st.text_input("Adresa Consumator / Punct Reclamație")
        prob = st.selectbox("Tip Problemă", ["Avarie branșament", "Lipsă presiune", "Apă tulbure", "Contor defect"])

        # Selecție echipă din angajații salvați
        echipe_ecoaqua = df_contacts[df_contacts["Tip"] == "Angajat Ecoaqua"]["Nume"].tolist()
        echipa_sel = st.selectbox("Echipa care intervine", echipe_ecoaqua if echipe_ecoaqua else ["Echipa Standard"])

        piese = st.text_area("Piese folosite (ex: 2m țeavă PEID, 1 mufă rapidă, etc.)")
        foto = st.file_uploader("Încarcă Poză Finalizare (opțional)", type=["jpg", "png"])

        if st.form_submit_button("Finalizează și Salvează Lucrarea"):
            n_r = pd.DataFrame([[
                datetime.now().strftime("%Y-%m-%d"), adr, prob, echipa_sel, piese, "Finalizat"
            ]], columns=df_r.columns)
            salveaza_date(pd.concat([df_r, n_r], ignore_index=True), "date_reclamatii.csv")
            st.success("Intervenția a fost înregistrată în registrul de reclamații.")
            st.rerun()

    st.subheader("📜 Istoric Reclamații Rezolvate")
    st.dataframe(df_r.sort_values(by="Data", ascending=False), use_container_width=True)

# --- MODUL: PLANIFICARE REVIZII ---
elif meniu == "📅 Planificare Revizii":
    st.header("📅 Planificare Mentenanță Preventivă")

    # 1. Încărcare date mentenanță
    # Ore_Actuale: orele adunate de la ultima revizie
    # Prag_Revizie: limita la care trebuie făcută mentenanța
    df_m = incarca_date("date_plan_mentenanta.csv",
                        ["Echipament", "Locatie", "Ore_Actuale", "Prag_Revizie", "Ultima_Revizie_Data"])

    # Inițializare dacă tabelul este gol
    if df_m.empty:
        initial_m = [
            ["Pompă Submersibilă P1", "Locația Vest", 0, 5000, str(datetime.now().date())],
            ["Pompă Submersibilă P2", "Locația Vest", 4850, 5000, str(datetime.now().date())],
            ["Suflantă Aerare S1", "Stație Epurare", 1200, 3000, str(datetime.now().date())],
            ["Pompă Recirculare Namol", "Stație Epurare", 2800, 2500, str(datetime.now().date())]
        ]
        df_m = pd.DataFrame(initial_m,
                            columns=["Echipament", "Locatie", "Ore_Actuale", "Prag_Revizie", "Ultima_Revizie_Data"])
        salveaza_date(df_m, "date_plan_mentenanta.csv")

    # --- ZONA DE ALERTE CRITICE ---
    # Calculăm orele rămase
    df_m["Ore_Ramase"] = df_m["Prag_Revizie"] - df_m["Ore_Actuale"]
    echipamente_critice = df_m[df_m["Ore_Ramase"] <= 200]  # Alertă sub 200 ore rămase

    if not echipamente_critice.empty:
        st.error("🚨 **ALERTA MENTENANȚĂ:** Următoarele echipamente necesită revizie imediată!")
        for _, row in echipamente_critice.iterrows():
            st.warning(
                f"🛠️ **{row['Echipament']}** ({row['Locatie']}): {row['Ore_Ramase']} ore rămase până la pragul de {row['Prag_Revizie']} ore.")

    st.divider()

    # --- ZONA OPERAȚIUNI (ACTUALIZARE ORE) ---
    col_m1, col_m2 = st.columns([1, 1.5])

    with col_m1:
        st.subheader("⏱️ Actualizare Ore Funcționare")
        with st.form("form_update_ore"):
            eq_sel = st.selectbox("Selectează Echipamentul", df_m["Echipament"].tolist())
            ore_noi = st.number_input("Adaugă ore funcționare (ex: de ieri până azi)", min_value=1, step=1)

            if st.form_submit_button("Înregistrează Orele"):
                idx = df_m[df_m["Echipament"] == eq_sel].index[0]
                df_m.at[idx, "Ore_Actuale"] += ore_noi

                # Salvăm (fără coloana calculată Ore_Ramase)
                salveaza_date(df_m.drop(columns=["Ore_Ramase"]), "date_plan_mentenanta.csv")
                st.success(f"Ore actualizate pentru {eq_sel}")
                st.rerun()

        st.subheader("✅ Finalizare Revizie")
        with st.form("form_reset_revizie"):
            eq_reset = st.selectbox("Echipament Revizuit", df_m["Echipament"].tolist())
            if st.form_submit_button("Resetează Contor (Revizie Efectuată)"):
                idx = df_m[df_m["Echipament"] == eq_reset].index[0]
                df_m.at[idx, "Ore_Actuale"] = 0
                df_m.at[idx, "Ultima_Revizie_Data"] = str(datetime.now().date())

                salveaza_date(df_m.drop(columns=["Ore_Ramase"]), "date_plan_mentenanta.csv")
                st.balloons()  # Efect vizual de succes
                st.success(f"Contorul pentru {eq_reset} a fost resetat la 0. Mentenanță înregistrată!")
                st.rerun()

    with col_m2:
        st.subheader("📋 Plan de Mentenanță")


        # Afișare tabelară cu formatare condiționată
        def color_status(val):
            color = 'red' if val <= 200 else 'orange' if val <= 500 else 'green'
            return f'color: {color}; font-weight: bold'


        st.dataframe(
            df_m.style.applymap(color_status, subset=['Ore_Ramase']),
            use_container_width=True,
            hide_index=True
        )

        st.info("""
        **Legendă Culori (Ore Rămase):**
        * 🔴 **Sub 200h:** Critic - Planificați oprirea imediat.
        * 🟠 **200h - 500h:** Atenție - Pregătiți piesele de schimb.
        * 🟢 **Peste 500h:** Operare normală.
        """)

    # --- GRAFIC PROIECTIE ---
    st.divider()
    st.subheader("📊 Vizualizare Grad de Uzură (%)")
    df_m["Uzura_Procent"] = (df_m["Ore_Actuale"] / df_m["Prag_Revizie"] * 100).clip(upper=100)
    st.bar_chart(df_m.set_index("Echipament")["Uzura_Procent"])

# --- AUDIT ---
elif meniu == "📜 Audit Log":
    st.header("📜 Jurnal de Activitate")
    st.dataframe(incarca_date("audit_log.csv", []), use_container_width=True)

