import os, re, io
import streamlit as st
import pdfplumber, openpyxl
from openpyxl.styles import PatternFill, Font, Alignment

st.set_page_config(page_title="Extractor OVT a Excel", page_icon="📄", layout="wide")

st.markdown("""
<style>
html, body, [class*="css"], h1, h2, h3, p, button, input {
    font-family: 'Consolas', monospace !important;
}
.stApp, [data-testid="stHeader"] {
    background-color: #F7F3E8 !important;
}
</style>
""", unsafe_allow_html=True)



LIMITES_IRSC = {
    1: (994.29, 4751.70),
    2: (1025.05, 4408.80),
    3: (1069.13, 4598.42),
    4: (1104.77, 4751.70),
}

def extraer_campo(patron, texto):
    m = re.search(patron, texto, re.IGNORECASE)
    return m.group(1).strip() if m else ""

def a_numero(valor):
    if not valor:
        return ""
    limpio = str(valor).replace(" ", "").replace(",", ".")
    try:
        num = float(limpio)
        return int(num) if num.is_integer() else num
    except ValueError:
        return valor

def limpiar_motivo(texto):
    m = re.search(r"(?:¿Cuál es el motivo principal|Quin és el motiu principal)(.*?)(?:Número de personas|Nombre de persones)", texto, re.DOTALL | re.IGNORECASE)
    if not m: return ""
    trozo = m.group(1)
    for f in [r"¿Cuál es el motivo principal por el que pide", r"¿Cuál es el motivo principal", r"por el que pide", r"una vivienda de la Bolsa de Vivienda de", r"Alquiler\?", r"Quin és el motiu principal pel qual", r"Quin és el motiu principal", r"pel qual", r"demaneu un habitatge de la Borsa", r"d'Habitatge de Lloguer\?"]:
        trozo = re.sub(f, "", trozo, flags=re.IGNORECASE)
    return " ".join(l.strip() for l in trozo.split("\n") if l.strip())
def procesar_pdfs_web(archivos_subidos):
    if not os.path.exists("plantilla.xlsm"):
        raise FileNotFoundError("No se encontró 'plantilla.xlsm' en el repositorio.")

    wb = openpyxl.load_workbook("plantilla.xlsm", keep_vba=True)
    if "Tots" not in wb.sheetnames: wb.create_sheet("Tots")
    hojas_datos = [s for s in wb.worksheets if s.title != "Tots"]
    ws = hojas_datos[0] if hojas_datos else wb.create_sheet("Solicitantes", 0)
    ws.title = "Solicitantes"
    if ws.max_row > 0: ws.delete_rows(1, ws.max_row)

    encabezados = ["Nº  ", "Registro", "Gestión", "Rol", "Nombre", "Apellidos", "Fecha de nacimiento", "DNI/NIE   ", "Teléfono  ", "Correo electrónico", "Dirección", "Ingresos brutos mensuales", "Ingresos totales estimados", "Motivo solicitud"]
    ws.append(encabezados)
    for celda in ws[1]: celda.font = Font(bold=True)

    azul = PatternFill(start_color="8EA9DB", end_color="8EA9DB", fill_type="solid")
    rojo = PatternFill(start_color="E74C3C", end_color="E74C3C", fill_type="solid")
    morado = PatternFill(start_color="F5B7B1", end_color="F5B7B1", fill_type="solid")
    centro = Alignment(horizontal="center", vertical="center")
    dnis, nombres, duplicados = set(), set(), 0

    for i, archivo in enumerate(archivos_subidos):
        num = i + 1
        with pdfplumber.open(archivo) as pdf:
            texto = "\n".join(p.extract_text() or "" for p in pdf.pages)

        partes = re.split(r"Datos de la unidad de|Dades de la unitat de", texto, flags=re.IGNORECASE)
        sol, resto = partes[0], (partes[1] if len(partes) > 1 else "")
        motivo = limpiar_motivo(resto)

        m_reg = re.search(r"(?:DATA I HORA REGISTRE|FECHA Y HORA REGISTRO):\s*(\d{2}/\d{2}/\d{4})(?:\s+(\d{2}:\d{2}:\d{2}))?", sol, re.IGNORECASE)
        fecha_reg = f"{m_reg.group(1)} {m_reg.group(2) or ''}".strip() if m_reg else ""

        gestion_raw = extraer_campo(r"(?:¿Qué quiere hacer\?|Què voleu fer\?)\s*(.+)", sol).lower()
        if "renov" in gestion_raw or "actuali" in gestion_raw: gestion = "Actualización"
        elif "inscri" in gestion_raw: gestion = "Inscripción"
        else: gestion = gestion_raw.capitalize()

        nombre, apellidos = "", ""
        m_nom = re.search(r"(?:DATOS PERSONALES DE LA PERSONA SOLICITANTE|DADES PERSONALS DE LA PERSONA SOL·LICITANT)(.*?)(?:Teléfono:|Telèfon:)", sol, re.DOTALL | re.IGNORECASE)
        if m_nom:
            lineas = []
            for l in m_nom.group(1).strip().split("\n"):
                l = re.sub(r"^(?:N[ÚU]M\.?\s*EXPEDIENT[E]?|N\.?º\s*EXPEDIENTE):\s*\S+\s*", "", l.strip(), flags=re.IGNORECASE)
                l = re.sub(r"^(?:N[ÚU]M\.?\s*REGISTR[EO]|N\.?º\s*REGISTRO):\s*\S+\s*", "", l, flags=re.IGNORECASE)
                l = re.sub(r"^(?:DATA I HORA REGISTRE|FECHA Y HORA REGISTRO):\s*\d{2}/\d{2}/\d{4}\s*", "", l, flags=re.IGNORECASE)
                l = re.sub(r"^(?:\d{2}/\d{2}/\d{4}|\d{2}:\d{2}:\d{2}|[\d-]+)\s*", "", l).strip()
                l = re.sub(r"\b(?:en\s+)?(?:esborrany|borrador)\b", "", l, flags=re.IGNORECASE).strip()
                if l: lineas.append(l)
            if len(lineas) >= 3: nombre, apellidos = lineas[0].upper(), f"{lineas[1]} {lineas[2]}".upper()
            elif len(lineas) == 2: nombre, apellidos = lineas[0].upper(), lineas[1].upper()

        dni = extraer_campo(r"Documento?:\s*([A-Z0-9]+)", sol).upper()
        telefono = a_numero(extraer_campo(r"Tel[éeè]fon[o]?:\s*([+\d\s]+)", sol))
        correo = extraer_campo(r"(?:Correo electr[óo]nico|Adre[çc]a electr[òo]nica):\s*(\S+)", sol).lower()

        nom_norm = " ".join(f"{nombre} {apellidos}".split())
        es_dup = (dni and dni in dnis) or (nom_norm and nom_norm in nombres)
        if es_dup: duplicados += 1
        else:
            if dni: dnis.add(dni)
            if nom_norm: nombres.add(nom_norm)

        via = extraer_campo(r"V[íi]a:\s*(.+)", sol)
        num_calle = extraer_campo(r"N[úu]mero:\s*(.+)", sol)
        piso = extraer_campo(r"Pis[o]?:\s*(.+)", sol)
        puerta = extraer_campo(r"(?:Puerta|Porta):\s*(.+)", sol)
        bloque = extraer_campo(r"(?:Bloque|Bloc):\s*(.+)", sol)
        esc = extraer_campo(r"(?:Escalera|Escala):\s*(.+)", sol)
        m_dir = re.search(r"Prov[íi]ncia:.*?(?:Esteu inscrit|¿Está inscrito)", sol, re.DOTALL | re.IGNORECASE)
        cp = extraer_campo(r"\b(\d{5})\b", m_dir.group(0)) if m_dir else extraer_campo(r"(?:C[óo]dig[o]?\s+postal|C\.?P\.?):.*?(\b\d{5}\b)", sol.replace("\n", " "))
        if not cp: cp = extraer_campo(r"\b(08\d{3})\b", sol)
        mun = extraer_campo(r"Municipi[o]?:\s*(.+)", sol)
        prov = extraer_campo(r"Prov[íi]ncia:\s*(.+)", sol)

        p_dir = [via, num_calle]
        if piso: p_dir.append(f"Piso {piso}")
        if puerta: p_dir.append(f"Puerta {puerta}")
        if bloque: p_dir.append(f"Bloque {bloque}")
        if esc: p_dir.append(f"Esc. {esc}")

        direccion = f"{', '.join(filter(None, p_dir))}, {cp} {mun} ({prov})".strip(", ")
        fecha = extraer_campo(r"(?:Fecha de nacimiento|Data de naixement)\s*(\d{2}/\d{2}/\d{4})", sol)
        ingresos = a_numero(extraer_campo(r"(?:Ingresos brutos mensuales|Ingressos bruts mensuals)\s*(\d+(?:[.,]\d+)?)", sol))

        suma_ingresos = float(ingresos) if isinstance(ingresos, (int, float)) else 0.0
        miembros_unidad = 1

        fila_ini = ws.max_row + 1
        ws.append([num, fecha_reg, gestion, "Titular", nombre, apellidos, fecha, dni, telefono, correo, direccion, ingresos, "", motivo])
        m_conv = re.split(r"Datos de las personas con las que vivirá|Dades de les persones amb qui conviureu", resto, flags=re.IGNORECASE)
        if len(m_conv) > 1:
            b_conv = re.split(r"Datos de la vivienda|Dades de l'habitatge", m_conv[1], flags=re.IGNORECASE)[0]
            nombres_c = [n.strip().upper() for n in re.findall(r"(?:Nombre|Nom)\s+([^\n]+)", b_conv, flags=re.IGNORECASE) if n.strip().upper() not in ("COGNOMS", "APELLIDOS")]
            apellidos_c = [a.strip().upper() for a in re.findall(r"(?:Apellidos|Cognoms)\s+([^\n]+)", b_conv, flags=re.IGNORECASE) if a.strip().upper() not in ("DATA DE NAIXEMENT", "FECHA DE NACIMIENTO")]
            fechas_c = re.findall(r"(?:Fecha de nacimiento|Data de naixement)\s*(\d{2}/\d{2}/\d{4})", b_conv, flags=re.IGNORECASE)
            ingresos_c = re.findall(r"(?:Ingresos brutos mensuales|Ingressos bruts mensuals)\s*(\d+(?:[.,]\d+)?)", b_conv, flags=re.IGNORECASE)

            if len(nombres_c) < len(fechas_c):
                bloques = re.findall(r"\n([A-ZÁÉÍÓÚÀÈÌÒÙÑÇ][A-ZÁÉÍÓÚÀÈÌÒÙÑÇ\s]+)\n([A-ZÁÉÍÓÚÀÈÌÒÙÑÇ][A-ZÁÉÍÓÚÀÈÌÒÙÑÇ\s]+)\n(\d{2}/\d{2}/\d{4})\n(?:Hombre|Mujer|Otro|Home|Dona|Altre)\n[^\n]+\n(\d+(?:[.,]\d+)?)", b_conv)
                for nom_b, ape_b, fec_b, ing_b in bloques:
                    nom_b, ape_b = nom_b.strip().upper(), ape_b.strip().upper()
                    if nom_b == nombre and ape_b == apellidos: continue
                    m_dni_p = re.search(rf"([A-Z0-9]{{7,12}})\s+(?:Nom\s+)?{re.escape(nom_b)}", b_conv, re.IGNORECASE)
                    dni_b = m_dni_p.group(1).upper() if m_dni_p and m_dni_p.group(1).upper() not in ("PASSAPORT", "PASAPORTE") else ""
                    if dni and dni_b == dni: continue
                    val_ing = a_numero(ing_b)
                    if isinstance(val_ing, (int, float)): suma_ingresos += float(val_ing)
                    miembros_unidad += 1
                    ws.append([num, fecha_reg, gestion, "", nom_b, ape_b, fec_b, dni_b, "", "", direccion, val_ing, "", motivo])
            else:
                for idx in range(len(nombres_c)):
                    nom_c = nombres_c[idx]
                    ape_c = apellidos_c[idx] if idx < len(apellidos_c) else ""
                    fec_c = fechas_c[idx] if idx < len(fechas_c) else ""
                    ing_c = a_numero(ingresos_c[idx]) if idx < len(ingresos_c) else ""
                    m_dni = re.search(rf"([A-Z0-9]{{7,12}})\s+(?:Nombre|Nom)\s+{re.escape(nom_c)}", b_conv, re.IGNORECASE)
                    dni_c = m_dni.group(1).upper() if m_dni and m_dni.group(1).upper() not in ("PASSAPORT", "PASAPORTE") else ""
                    if (dni and dni_c == dni) or (nom_c == nombre and ape_c == apellidos): continue
                    if isinstance(ing_c, (int, float)): suma_ingresos += float(ing_c)
                    miembros_unidad += 1
                    ws.append([num, fecha_reg, gestion, "", nom_c, ape_c, fec_c, dni_c, "", "", direccion, ing_c, "", motivo])

        ws.cell(row=fila_ini, column=13, value=int(suma_ingresos) if suma_ingresos.is_integer() else round(suma_ingresos, 2))
        lim_inf, lim_sup = LIMITES_IRSC[min(miembros_unidad, 4)]
        fuera_irsc = (suma_ingresos < lim_inf) or (suma_ingresos > lim_sup)

        if es_dup:
            for f in range(fila_ini, ws.max_row + 1):
                for c in ws[f]: c.fill = rojo
        elif fuera_irsc:
            for f in range(fila_ini, ws.max_row + 1):
                for c in ws[f]: c.fill = morado

        if i < len(archivos_subidos) - 1:
            ws.append([""] * len(encabezados))
            for col_idx in range(1, len(encabezados) + 1):
                ws.cell(row=ws.max_row, column=col_idx).fill = azul

    for fila in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=len(encabezados)):
        for celda in fila: celda.alignment = centro
    for fila in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=9, max_col=9):
        for celda in fila: celda.number_format = "0"
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = max(len(str(c.value or "")) for c in col) + 3

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer, duplicados
def comprobar_password():
    if "autenticado" not in st.session_state:
        st.session_state.autenticado = False
    if st.session_state.autenticado:
        return True

    st.title("🔒 Acceso restringido")
    clave = st.text_input("Introduce la contraseña:", type="password")
    if st.button("Entrar"):
        clave_correcta = st.secrets.get("PASSWORD", "xoxo")
        if clave == clave_correcta:
            st.session_state.autenticado = True
            st.rerun()
        else:
            st.error("Contraseña incorrecta.")
    return False

if comprobar_password():
    if "uploader_key" not in st.session_state:
        st.session_state.uploader_key = 0

    st.header("Extractor de Solicitudes OVT a Excel")
    st.write("Esta aplicación extrae el contenido de las solicitudes OVT y genera un Excel.")
    st.write("Esta aplicación es propiedad de Darío B. A.")

    st.markdown("<div style='margin-top: 30px;'></div>", unsafe_allow_html=True)
    archivos = st.file_uploader(
        "Arrastra o selecciona los archivos PDF",
        type=["pdf"],
        accept_multiple_files=True,
        key=f"pdf_uploader_{st.session_state.uploader_key}"
    )

    if archivos:
        if st.button("Procesar PDFs y Generar Excel", type="primary"):
            with st.spinner("Extrayendo datos..."):
                try:
                    excel_bytes, dups = procesar_pdfs_web(archivos)
                    st.success(f"Extraídos {len(archivos)} PDF(s) correctamente." + (f" Detectados {dups} duplicado(s)." if dups else ""))
                    st.download_button(
                        label="📥 Descargar Excel (.xlsm)",
                        data=excel_bytes,
                        file_name="solicitudes_vivienda.xlsm",
                        mime="application/vnd.ms-excel.sheet.macroEnabled.12"
                    )
                except Exception as e:
                    st.error(f"Error al procesar: {e}")

        st.markdown("<div style='margin-top: 15px;'></div>", unsafe_allow_html=True)
        if st.button("🔄 Realizar nueva extracción"):
            st.session_state.uploader_key += 1
            st.rerun()

