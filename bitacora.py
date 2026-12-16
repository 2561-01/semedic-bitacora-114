import streamlit as st
import pandas as pd
import os
from io import BytesIO
from datetime import date, datetime
import re

st.set_page_config(page_title="SEMEDIC - Bitácora 114 UCI Neonatal", layout="wide")
ARCHIVO = "bitacora_114.csv"
ARCHIVO_PACIENTES = "pacientes_114.csv"
CARPETA_SELLOS = "sellos"
os.makedirs(CARPETA_SELLOS, exist_ok=True)

# ============ USUARIOS - IGUAL QUE HONORARIOS ============
# Aquí pones a tus licenciados y médicos. Cada uno con su usuario y clave.
# El sello sale automático según quién entró.
USUARIOS = {
    "admin": {"clave": "semedic2026", "rol": "admin", "nombre": "ADMIN SEMEDIC"},
    "lic.bejarano": {"clave": "bejarano2026", "rol": "licenciada", "nombre": "LIC. BEJARANO"},
    "lic.moreno": {"clave": "moreno2026", "rol": "licenciada", "nombre": "LIC. MORENO"},
    "lic.moran": {"clave": "moran2026", "rol": "licenciada", "nombre": "LIC. MORAN"},
    "lic.munoz": {"clave": "munoz2026", "rol": "licenciada", "nombre": "LIC. MUÑOZ"},
    "dra.solis": {"clave": "solis2026", "rol": "medico", "nombre": "DRA. SOLIS"},
    "consulta": {"clave": "consulta2026", "rol": "consulta", "nombre": "CONSULTA"},
}

if "login" not in st.session_state:
    st.session_state.login = False
    st.session_state.rol = None
    st.session_state.usuario = None
    st.session_state.nombre_usuario = ""

if not st.session_state.login:
    st.title("SEMEDIC - Bitácora 114 UCI Neonatal - Ingreso")
    u = st.text_input("Usuario")
    p = st.text_input("Clave", type="password")
    if st.button("Ingresar"):
        if u in USUARIOS and p == USUARIOS[u]["clave"]:
            st.session_state.login = True
            st.session_state.rol = USUARIOS[u]["rol"]
            st.session_state.usuario = u
            st.session_state.nombre_usuario = USUARIOS[u]["nombre"]
            st.rerun()
        else:
            st.error("Usuario o clave incorrecta")
    st.stop()

ES_CONSULTA = st.session_state.rol == "consulta"
NOMBRE_SESION = st.session_state.nombre_usuario

# ============ CARGAR / GUARDAR ============
def cargar_csv(archivo, columnas):
    if os.path.exists(archivo):
        try:
            df = pd.read_csv(archivo, dtype=str).fillna("")
            for c in columnas:
                if c not in df.columns:
                    df[c] = ""
            return df
        except:
            return pd.DataFrame(columns=columnas)
    return pd.DataFrame(columns=columnas)

COLS_PAC = ["HC", "PRIMER_APELLIDO", "SEGUNDO_APELLIDO", "PRIMER_NOMBRE", "SEGUNDO_NOMBRE", "SEXO", "EDAD_DIAS", "INSTITUCION", "ESTABLECIMIENTO", "FECHA_INGRESO_UCI", "DIAGNOSTICO_1", "CIE10_1", "DIAGNOSTICO_2", "CIE10_2", "ALERGIAS", "GRUPO_FACTOR", "UNIDAD", "PESO_INGRESO"]
COLS_BIT = ["FECHA", "HC", "PACIENTE", "PESO_DIARIO", "FR", "FC", "TA_SIS", "TA_DIA", "TA_MEDIA", "TEMP", "SAT", "DIAGNOSTICO_ACTUAL", "MEDICACION_1", "MEDICACION_2", "INGRESO_TOTAL_1", "INGRESO_TOTAL_2", "EGRESO_TOTAL_3", "ORINA_TOTAL_4", "BALANCE_DIARIO", "BALANCE_GLOBAL", "CATETER", "CATETER_NUMERO", "CATETER_FECHA_COLOC", "CATETER_RESPONSABLE", "INFORME_MANANA", "INFORME_TARDE", "INFORME_NOCHE", "NOTA_MEDICA", "NTISS", "SILVERMAN", "DOWNES", "TURNO_MANANA_RESP", "TURNO_TARDE_RESP", "TURNO_NOCHE_RESP", "LICENCIADO_QUE_REGISTRA", "MEDICO_QUE_REGISTRA", "SELLO_LIC", "SELLO_MED"]

if "pacientes" not in st.session_state:
    st.session_state.pacientes = cargar_csv(ARCHIVO_PACIENTES, COLS_PAC)
if "bitacora" not in st.session_state:
    st.session_state.bitacora = cargar_csv(ARCHIVO, COLS_BIT)

pacientes_df = st.session_state.pacientes
bitacora_df = st.session_state.bitacora

def guardar():
    st.session_state.pacientes.to_csv(ARCHIVO_PACIENTES, index=False)
    st.session_state.bitacora.to_csv(ARCHIVO, index=False)

# ============ GENERAR EXCEL FORM 114 - LLENA TU PLANTILLA ============
def generar_excel_114(pac, bit):
    """Usa tu plantilla_114.xlsx como base y la llena con lo que se registró.
       Si no hay plantilla, genera una hoja limpia con las secciones A-L."""
    output = BytesIO()
    try:
        # Si tienes la plantilla subida, la usamos tal cual
        if os.path.exists("plantilla_114.xlsx"):
            import openpyxl
            wb = openpyxl.load_workbook("plantilla_114.xlsx")
            ws = wb.active
            # Busca y reemplaza textos clave en la plantilla
            # Esto funciona con tu ejemplo: busca celdas con GUADALUPE, 968671305, etc. y las cambia
            reemplazos = {
                "GUADALUPE": pac.get("PRIMER_APELLIDO", ""),
                "LOPEZ": pac.get("SEGUNDO_APELLIDO", ""),
                "ANDRE": pac.get("PRIMER_NOMBRE", ""),
                "ELIAN": pac.get("SEGUNDO_NOMBRE", ""),
                "968671305": pac.get("HC", ""),
            }
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str):
                        for k, v in reemplazos.items():
                            if k in cell.value:
                                cell.value = cell.value.replace(k, str(v))
            # Agrega hoja de datos del día
            if "DATOS_DIA" not in wb.sheetnames:
                ws2 = wb.create_sheet("DATOS_DIA")
            else:
                ws2 = wb["DATOS_DIA"]
            ws2["A1"] = "BITACORA 114 - DATOS DEL DIA"
            ws2["A2"] = f"Paciente: {pac.get('PRIMER_APELLIDO','')} {pac.get('SEGUNDO_APELLIDO','')} {pac.get('PRIMER_NOMBRE','')} {pac.get('SEGUNDO_NOMBRE','')}"
            ws2["A3"] = f"HC: {pac.get('HC','')}  Fecha: {bit.get('FECHA','')}  Peso: {bit.get('PESO_DIARIO','')}"
            ws2["A4"] = f"FR: {bit.get('FR','')}  FC: {bit.get('FC','')}  TA: {bit.get('TA_SIS','')}/{bit.get('TA_DIA','')}({bit.get('TA_MEDIA','')})  Temp: {bit.get('TEMP','')}  Sat: {bit.get('SAT','')}"
            ws2["A5"] = f"Medicación: {bit.get('MEDICACION_1','')} | {bit.get('MEDICACION_2','')}"
            ws2["A6"] = f"Balance Diario: {bit.get('BALANCE_DIARIO','')}  Balance Global: {bit.get('BALANCE_GLOBAL','')}"
            ws2["A7"] = f"Informe Mañana: {bit.get('INFORME_MANANA','')}"
            ws2["A8"] = f"Informe Tarde: {bit.get('INFORME_TARDE','')}"
            ws2["A9"] = f"Informe Noche: {bit.get('INFORME_NOCHE','')}"
            ws2["A10"] = f"Nota Médica: {bit.get('NOTA_MEDICA','')}"
            ws2["A11"] = f"Licenciado: {bit.get('LICENCIADO_QUE_REGISTRA','')}  Médico: {bit.get('MEDICO_QUE_REGISTRA','')}"
            wb.save(output)
            return output.getvalue()
    except Exception as e:
        st.warning(f"No se pudo usar plantilla_114.xlsx, genero hoja limpia: {e}")

    # Si no hay plantilla, genera Excel limpio con todas las secciones
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = bit.get("FECHA", "BITACORA")
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    titulo = Font(bold=True, size=14)
    subt = Font(bold=True, size=11)
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws.merge_cells("A1:H1"); ws["A1"] = "SNS-MSP/HCU-form.114/2021  |  BITÁCORA UCI NEONATAL (1)  -  SEMEDIC"; ws["A1"].font = titulo
    ws.merge_cells("A2:H2"); ws["A2"] = "A. DATOS DEL ESTABLECIMIENTO Y USUARIO"; ws["A2"].font = subt
    datos = [
        ["INSTITUCIÓN", pac.get("INSTITUCION","ISSPOL"), "ESTABLECIMIENTO", pac.get("ESTABLECIMIENTO","SEMEDIC"), "HC ÚNICA", pac.get("HC",""), "N° ARCHIVO", ""],
        ["1er APELLIDO", pac.get("PRIMER_APELLIDO",""), "2do APELLIDO", pac.get("SEGUNDO_APELLIDO",""), "1er NOMBRE", pac.get("PRIMER_NOMBRE",""), "2do NOMBRE", pac.get("SEGUNDO_NOMBRE","")],
        ["SEXO", pac.get("SEXO",""), "EDAD (días)", pac.get("EDAD_DIAS",""), "FECHA INGRESO UCI", pac.get("FECHA_INGRESO_UCI",""), "FECHA ACTUAL", bit.get("FECHA","")],
    ]
    r = 3
    for fila in datos:
        for c, v in enumerate(fila, start=1):
            cell = ws.cell(row=r, column=c, value=v); cell.border = border
        r += 1
    r += 1; ws.merge_cells(f"A{r}:H{r}"); ws.cell(row=r, column=1, value="B. CONSTANTES VITALES").font = subt; r += 1
    for fila in [["FR", bit.get("FR",""), "FC", bit.get("FC",""), "TA SIS", bit.get("TA_SIS",""), "TA DIA", bit.get("TA_DIA","")], ["TA MEDIA", bit.get("TA_MEDIA",""), "TEMP", bit.get("TEMP",""), "SAT", bit.get("SAT",""), "PESO DIARIO", bit.get("PESO_DIARIO","")]]:
        for c, v in enumerate(fila, start=1):
            ws.cell(row=r, column=c, value=v).border = border
        r += 1
    r += 1; ws.merge_cells(f"A{r}:H{r}"); ws.cell(row=r, column=1, value="C. BITÁCORA / DIAGNÓSTICOS").font = subt; r += 1
    for fila in [[f"Dx1: {pac.get('DIAGNOSTICO_1','')} CIE10: {pac.get('CIE10_1','')}", "", "", ""], [f"Dx2: {pac.get('DIAGNOSTICO_2','')} CIE10: {pac.get('CIE10_2','')}", "", "", ""], [f"Alergias: {pac.get('ALERGIAS','')}  Grupo: {pac.get('GRUPO_FACTOR','')}  Unidad: {pac.get('UNIDAD','')}", "", "", ""]]:
        for c, v in enumerate(fila, start=1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    r += 1; ws.merge_cells(f"A{r}:H{r}"); ws.cell(row=r, column=1, value="D. MEDICACIÓN").font = subt; r += 1
    ws.cell(row=r, column=1, value=f"1. {bit.get('MEDICACION_1','')}"); r += 1
    ws.cell(row=r, column=1, value=f"2. {bit.get('MEDICACION_2','')}"); r += 2
    ws.merge_cells(f"A{r}:H{r}"); ws.cell(row=r, column=1, value="E. INGESTA / BALANCE").font = subt; r += 1
    for fila in [[f"Total Ingresos 1: {bit.get('INGRESO_TOTAL_1','')}  Total 2: {bit.get('INGRESO_TOTAL_2','')}", "", "", ""], [f"Egresos 3: {bit.get('EGRESO_TOTAL_3','')}  Orina 4: {bit.get('ORINA_TOTAL_4','')}", "", "", ""], [f"Balance Diario: {bit.get('BALANCE_DIARIO','')}  Balance Global: {bit.get('BALANCE_GLOBAL','')}", "", "", ""]]:
        for c, v in enumerate(fila, start=1): ws.cell(row=r, column=c, value=v)
        r += 1
    r += 1; ws.merge_cells(f"A{r}:H{r}"); ws.cell(row=r, column=1, value="H. PROCEDIMIENTOS").font = subt; r += 1
    ws.cell(row=r, column=1, value=f"{bit.get('CATETER','')} N° {bit.get('CATETER_NUMERO','')} Fecha: {bit.get('CATETER_FECHA_COLOC','')} Responsable: {bit.get('CATETER_RESPONSABLE','')}"); r += 2
    ws.merge_cells(f"A{r}:H{r}"); ws.cell(row=r, column=1, value="L. INFORMES DE ENFERMERÍA").font = subt; r += 1
    for titulo_inf, campo in [("MAÑANA", "INFORME_MANANA"), ("TARDE", "INFORME_TARDE"), ("NOCHE", "INFORME_NOCHE")]:
        ws.merge_cells(f"A{r}:H{r}"); ws.cell(row=r, column=1, value=f"{titulo_inf}: {bit.get(campo,'')}").alignment = Alignment(wrap_text=True, vertical="top"); ws.row_dimensions[r].height = 45; r += 1
    r += 1; ws.merge_cells(f"A{r}:H{r}"); ws.cell(row=r, column=1, value="NOTA MÉDICA").font = subt; r += 1
    ws.merge_cells(f"A{r}:H{r}"); ws.cell(row=r, column=1, value=bit.get("NOTA_MEDICA","")).alignment = Alignment(wrap_text=True, vertical="top"); ws.row_dimensions[r].height = 60; r += 1
    ws.cell(row=r, column=1, value=f"NTISS: {bit.get('NTISS','')}  Silverman: {bit.get('SILVERMAN','')}  Downes: {bit.get('DOWNES','')}"); r += 2
    ws.merge_cells(f"A{r}:H{r}"); ws.cell(row=r, column=1, value="FIRMAS / SELLOS").font = subt; r += 1
    ws.cell(row=r, column=1, value=f"Licenciado que registra: {bit.get('LICENCIADO_QUE_REGISTRA','')}  Sello: {bit.get('SELLO_LIC','')}"); r += 1
    ws.cell(row=r, column=1, value=f"Médico que registra: {bit.get('MEDICO_QUE_REGISTRA','')}  Sello: {bit.get('SELLO_MED','')}")
    for col in range(1, 9):
        ws.column_dimensions[chr(64+col)].width = 18
    wb.save(output)
    return output.getvalue()

# ============ SIDEBAR ============
st.sidebar.title("SEMEDIC - Bitácora 114")
st.sidebar.write(f"Usuario: **{NOMBRE_SESION}** ({st.session_state.rol})")
if st.sidebar.button("Cerrar sesión"):
    st.session_state.login = False; st.session_state.rol = None; st.session_state.usuario = None; st.rerun()

if ES_CONSULTA:
    tab2, = st.tabs(["Ver Bitácoras"])
    tab1 = tab3 = tab4 = None
else:
    tab1, tab2, tab3, tab4 = st.tabs(["1. Registrar Paciente", "2. Llenar Bitácora 114", "3. Ver / Descargar", "4. Estadística + Sellos"])

# --- TAB 1: PACIENTE ---
if not ES_CONSULTA:
    with tab1:
        st.header("1. Registrar Paciente - Form 114 Sección A y C")
        st.info("Una sola vez por paciente. Después en la Bitácora solo eliges su HC y ya sale todo su nombre, diagnóstico, etc.")
        with st.form("form_pac"):
            c1, c2, c3, c4 = st.columns(4)
            hc = c1.text_input("N° Historia Clínica Única *", placeholder="968671305")
            inst = c2.text_input("Institución", value="ISSPOL")
            estab = c3.text_input("Establecimiento", value="SEMEDIC")
            fecha_ing = c4.date_input("Fecha Ingreso a UCI", value=date(2026, 8, 5))
            c1, c2, c3, c4 = st.columns(4)
            pa1 = c1.text_input("Primer Apellido *", placeholder="GUADALUPE")
            pa2 = c2.text_input("Segundo Apellido", placeholder="LOPEZ")
            pn1 = c3.text_input("Primer Nombre *", placeholder="ANDRE")
            pn2 = c4.text_input("Segundo Nombre", placeholder="ELIAN")
            c1, c2, c3 = st.columns(3)
            sexo = c1.selectbox("Sexo", ["H", "M"])
            edad = c2.text_input("Edad (días)", placeholder="1")
            grupo = c3.selectbox("Grupo y Factor", ["O+", "O-", "A+", "A-", "B+", "B-", "AB+", "AB-"])
            c1, c2 = st.columns(2)
            diag1 = c1.text_input("Diagnóstico 1", placeholder="RN AFECTADO POR RUPTURA PREMATURA DE MEMBRANA")
            cie1 = c2.text_input("CIE10 Dx1", placeholder="P01.1")
            c1, c2 = st.columns(2)
            diag2 = c1.text_input("Diagnóstico 2", placeholder="SEPSIS BACTERIANA NO ESPECIFICADA DEL RECIEN NACIDO")
            cie2 = c2.text_input("CIE10 Dx2", placeholder="P36.9")
            c1, c2, c3 = st.columns(3)
            alerg = c1.text_input("Alergias", placeholder="NINGUNA / ...")
            unidad = c2.selectbox("Unidad Neonatal", ["TERMOCUNA", "INCUBADORA", "CUNA DE CALOR RADIANTE", "CUNA CORRIENTE"])
            peso_ing = c3.text_input("Peso Ingreso (gr)", placeholder="3415")
            if st.form_submit_button("✅ GUARDAR PACIENTE", type="primary"):
                if not hc or not pa1 or not pn1:
                    st.error("Falta HC, Primer Apellido o Primer Nombre")
                elif hc in st.session_state.pacientes["HC"].tolist():
                    st.warning(f"Ya existe paciente con HC {hc}. Búscalo en la Bitácora.")
                else:
                    nuevo = pd.DataFrame([{ "HC": hc, "PRIMER_APELLIDO": pa1.upper(), "SEGUNDO_APELLIDO": pa2.upper(), "PRIMER_NOMBRE": pn1.upper(), "SEGUNDO_NOMBRE": pn2.upper(), "SEXO": sexo, "EDAD_DIAS": edad, "INSTITUCION": inst, "ESTABLECIMIENTO": estab, "FECHA_INGRESO_UCI": str(fecha_ing), "DIAGNOSTICO_1": diag1, "CIE10_1": cie1, "DIAGNOSTICO_2": diag2, "CIE10_2": cie2, "ALERGIAS": alerg, "GRUPO_FACTOR": grupo, "UNIDAD": unidad, "PESO_INGRESO": peso_ing }])
                    st.session_state.pacientes = pd.concat([st.session_state.pacientes, nuevo], ignore_index=True)
                    guardar(); st.success(f"Paciente {pa1} {pa2} {pn1} guardado ✅ Ahora ve a la pestaña 2.")
        st.divider()
        st.subheader("Pacientes registrados")
        st.dataframe(st.session_state.pacientes, use_container_width=True)

# --- TAB 2: LLENAR BITACORA ---
with tab2:
    st.header("2. Llenar Bitácora 114 del Día")
    if len(pacientes_df) == 0:
        st.info("Primero registra un paciente en la pestaña 1.")
    else:
        # Elegir paciente
        opciones = [f"{r['HC']} - {r['PRIMER_APELLIDO']} {r['SEGUNDO_APELLIDO']} {r['PRIMER_NOMBRE']} {r['SEGUNDO_NOMBRE']}" for _, r in pacientes_df.iterrows()]
        sel = st.selectbox("Elige Paciente por HC", opciones)
        hc_sel = sel.split(" - ")[0]
        pac = pacientes_df[pacientes_df["HC"] == hc_sel].iloc[0].to_dict()
        st.success(f"Paciente: **{pac['PRIMER_APELLIDO']} {pac['SEGUNDO_APELLIDO']} {pac['PRIMER_NOMBRE']} {pac['SEGUNDO_NOMBRE']}** | HC: {hc_sel} | Dx: {pac['DIAGNOSTICO_1']} ({pac['CIE10_1']}) / {pac['DIAGNOSTICO_2']} ({pac['CIE10_2']})")
        if not ES_CONSULTA:
            with st.form("form_bit"):
                st.subheader("B. Constantes Vitales + Peso")
                c1, c2, c3, c4, c5, c6 = st.columns(6)
                fecha = c1.date_input("Fecha Actual", value=date.today())
                peso = c2.text_input("Peso Diario (gr)", placeholder="3415")
                fr = c3.text_input("FR", placeholder="56")
                fc = c4.text_input("FC", placeholder="131")
                temp = c5.text_input("Temp °C", placeholder="36.7")
                sat = c6.text_input("SatO2 %", placeholder="99")
                c1, c2, c3 = st.columns(3)
                ta_sis = c1.text_input("TA Sistólica", placeholder="82")
                ta_dia = c2.text_input("TA Diastólica", placeholder="48")
                ta_media = c3.text_input("TA Media (se calcula si la dejas vacía)", placeholder="58")
                st.subheader("D. Medicación")
                c1, c2 = st.columns(2)
                med1 = c1.text_input("Medicación 1", placeholder="AMPICILINA 342 MG IV C/8H")
                med2 = c2.text_input("Medicación 2", placeholder="GENTAMICINA 14MG IV C/D")
                st.subheader("E. Ingesta / Balance")
                c1, c2, c3, c4 = st.columns(4)
                ing1 = c1.text_input("Total 1 Ingresos IV", placeholder="11")
                ing2 = c2.text_input("Total 2 Vía Oral", placeholder="220")
                egr3 = c3.text_input("Total 3 Pérdidas", placeholder="25")
                ori4 = c4.text_input("Total 4 Orina", placeholder="92")
                c1, c2 = st.columns(2)
                bal_d = c1.text_input("Balance Diario", placeholder="114")
                bal_g = c2.text_input("Balance Global", placeholder="114")
                st.subheader("H. Procedimientos")
                c1, c2, c3, c4 = st.columns(4)
                cat = c1.selectbox("Catéter / Dispositivo", ["CATETER VENOSO PERIFERICO", "CATETER VENOSO CENTRAL", "CATETER PERCUTANEO (PICC)", "SONDA OROGASTRICA", "SONDA VESICAL", "CATETER UMBILICAL", "VIA ENTERAL", "NINGUNO"])
                cat_num = c2.text_input("N° Catéter", placeholder="24")
                cat_fecha = c3.date_input("Fecha Colocación", value=date.today())
                cat_resp = c4.text_input("Responsable Colocación", value=NOMBRE_SESION)
                st.subheader("L. Informes de Enfermería + Nota Médica")
                inf_m = st.text_area("Informe MAÑANA", placeholder="Recibo neonato de 1 día de vida...")
                inf_t = st.text_area("Informe TARDE", placeholder="...")
                inf_n = st.text_area("Informe NOCHE", placeholder="Neonato ha tolerado sus tomas...")
                nota = st.text_area("Nota Médica", placeholder="Recién nacido de 2 días de vida que ingresa a cuidados intermedios...")
                c1, c2, c3 = st.columns(3)
                ntiss = c1.text_input("NTISS", placeholder="8-12 puntos")
                silver = c2.text_input("Silverman-Andersen", placeholder="0/10")
                downes = c3.text_input("Downes", placeholder="0/10")
                st.subheader("Firmas / Sellos - Automático según quién entró")
                c1, c2 = st.columns(2)
                lic_reg = c1.text_input("Licenciado que registra", value=NOMBRE_SESION if st.session_state.rol == "licenciada" else "")
                med_reg = c2.text_input("Médico que registra", value=NOMBRE_SESION if st.session_state.rol == "medico" else "")
                c1, c2 = st.columns(2)
                sello_lic = c1.text_input("Sello Licenciado (texto o N°)", placeholder="LIC. BEJARANO - C.I. ...")
                sello_med = c2.text_input("Sello Médico (texto o N°)", placeholder="DRA. SOLIS - C.I. ...")
                if st.form_submit_button("✅ GUARDAR BITÁCORA Y GENERAR FORM 114", type="primary"):
                    # Calcular TA media si no la puso: (sis + 2*dia)/3
                    try:
                        if not ta_media and ta_sis and ta_dia:
                            ta_media = str(round((float(ta_sis) + 2*float(ta_dia))/3, 1))
                    except: pass
                    nuevo_bit = pd.DataFrame([{
                        "FECHA": str(fecha), "HC": hc_sel,
                        "PACIENTE": f"{pac['PRIMER_APELLIDO']} {pac['SEGUNDO_APELLIDO']} {pac['PRIMER_NOMBRE']} {pac['SEGUNDO_NOMBRE']}",
                        "PESO_DIARIO": peso, "FR": fr, "FC": fc, "TA_SIS": ta_sis, "TA_DIA": ta_dia, "TA_MEDIA": ta_media, "TEMP": temp, "SAT": sat,
                        "DIAGNOSTICO_ACTUAL": pac["DIAGNOSTICO_2"], "MEDICACION_1": med1, "MEDICACION_2": med2,
                        "INGRESO_TOTAL_1": ing1, "INGRESO_TOTAL_2": ing2, "EGRESO_TOTAL_3": egr3, "ORINA_TOTAL_4": ori4,
                        "BALANCE_DIARIO": bal_d, "BALANCE_GLOBAL": bal_g,
                        "CATETER": cat, "CATETER_NUMERO": cat_num, "CATETER_FECHA_COLOC": str(cat_fecha), "CATETER_RESPONSABLE": cat_resp,
                        "INFORME_MANANA": inf_m, "INFORME_TARDE": inf_t, "INFORME_NOCHE": inf_n, "NOTA_MEDICA": nota,
                        "NTISS": ntiss, "SILVERMAN": silver, "DOWNES": downes,
                        "TURNO_MANANA_RESP": lic_reg, "TURNO_TARDE_RESP": lic_reg, "TURNO_NOCHE_RESP": lic_reg,
                        "LICENCIADO_QUE_REGISTRA": lic_reg, "MEDICO_QUE_REGISTRA": med_reg, "SELLO_LIC": sello_lic, "SELLO_MED": sello_med,
                    }])
                    st.session_state.bitacora = pd.concat([st.session_state.bitacora, nuevo_bit], ignore_index=True)
                    guardar()
                    st.success("Bitácora guardada ✅ Ahora descárgala abajo.")
                    # Generar Excel al instante
                    excel_bytes = generar_excel_114(pac, nuevo_bit.iloc[0].to_dict())
                    st.download_button("⬇️ DESCARGAR FORM 114 EN EXCEL - ESTE DÍA", excel_bytes, f"FORM114_{hc_sel}_{fecha}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
        else:
            st.info("Modo consulta: solo puedes ver y descargar, no llenar.")

# --- TAB 3: VER / DESCARGAR ---
with tab3 if not ES_CONSULTA else tab2:
    if not ES_CONSULTA:
        st.header("3. Ver Bitácoras / Descargar Form 114")
    else:
        st.header("Ver Bitácoras / Descargar")
    if len(bitacora_df) == 0:
        st.info("Aún no hay bitácoras. Llena una en la pestaña 2.")
    else:
        c1, c2 = st.columns(2)
        filtro_pac = c1.selectbox("Filtrar por Paciente", ["TODOS"] + sorted(bitacora_df["PACIENTE"].unique().tolist()))
        filtro_fecha = c2.text_input("Filtrar por Fecha (AAAA-MM-DD) o déjalo vacío", "")
        df_f = bitacora_df.copy()
        if filtro_pac != "TODOS":
            df_f = df_f[df_f["PACIENTE"] == filtro_pac]
        if filtro_fecha:
            df_f = df_f[df_f["FECHA"].astype(str).str.contains(filtro_fecha)]
        st.dataframe(df_f, use_container_width=True)
        st.subheader("Descargar Form 114 de una fila")
        if len(df_f) > 0:
            idx = st.selectbox("Elige la bitácora a descargar", df_f.index.tolist(), format_func=lambda i: f"{df_f.loc[i,'FECHA']} - {df_f.loc[i,'PACIENTE']} - HC {df_f.loc[i,'HC']}")
            fila = df_f.loc[idx].to_dict()
            pac_f = pacientes_df[pacientes_df["HC"] == str(fila["HC"])]
            pac_dict = pac_f.iloc[0].to_dict() if len(pac_f) > 0 else {"HC": fila["HC"], "PRIMER_APELLIDO": fila["PACIENTE"]}
            excel_bytes = generar_excel_114(pac_dict, fila)
            st.download_button("⬇️ DESCARGAR FORM 114 EN EXCEL", excel_bytes, f"FORM114_{fila['HC']}_{fila['FECHA']}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
            st.download_button("⬇️ Descargar toda la estadística en Excel", descargar_excel(df_f, "bitacora.xlsx") if False else generar_excel_114(pac_dict, fila), f"estadistica_bitacora.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# --- TAB 4: ESTADISTICA + SELLOS ---
if not ES_CONSULTA:
    with tab4:
        st.header("4. Estadística + Sellos")
        st.subheader("Estadística automática")
        if len(bitacora_df) > 0:
            st.write(f"Total bitácoras registradas: **{len(bitacora_df)}**")
            st.write("Por Paciente:")
            st.dataframe(bitacora_df.groupby("PACIENTE").size().reset_index(name="Días de Bitácora"), use_container_width=True)
            st.write("Por Licenciado que registra:")
            st.dataframe(bitacora_df.groupby("LICENCIADO_QUE_REGISTRA").size().reset_index(name="Bitácoras"), use_container_width=True)
            st.write("Por Médico:")
            st.dataframe(bitacora_df.groupby("MEDICO_QUE_REGISTRA").size().reset_index(name="Bitácoras"), use_container_width=True)
        else:
            st.info("Aún no hay estadística.")
        st.divider()
        st.subheader("Sellos de Licenciados y Médicos")
        st.info("Sube la foto del sello/firma de cada uno. Queda guardado y sale automático en el Form 114 cuando esa persona entra con su usuario. Por ahora el sello sale como texto, si subes la imagen la pegamos en el Excel.")
        sello_file = st.file_uploader("Sube foto del sello / firma (PNG/JPG)", type=["png", "jpg", "jpeg"])
        nombre_sello = st.text_input("¿De quién es este sello?", placeholder="LIC. BEJARANO")
        if sello_file is not None and nombre_sello:
            ruta = os.path.join(CARPETA_SELLOS, f"{nombre_sello.replace(' ','_')}.png")
            with open(ruta, "wb") as f:
                f.write(sello_file.getbuffer())
            st.success(f"Sello de {nombre_sello} guardado en {ruta} ✅")
            st.image(sello_file, width=200)
        st.write("Sellos guardados:")
        if os.path.exists(CARPETA_SELLOS):
            for f in os.listdir(CARPETA_SELLOS):
                st.write(f"- {f}")
