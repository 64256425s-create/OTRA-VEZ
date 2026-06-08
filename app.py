from flask import Flask, render_template, request, send_file
import io
import re
from docx import Document
from docx.shared import Pt, Inches
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.enum.text import WD_ALIGN_PARAGRAPH

app = Flask(__name__)

# ==========================================
# 1. HERRAMIENTAS Y DICCIONARIOS GLOBALES
# ==========================================
DICCIONARIO_BANCOS = {
    "0102": "BANCO DE VENEZUELA", "0104": "BANCO VENEZOLANO DE CREDITO",
    "0105": "BANCO MERCANTIL", "0108": "BANCO PROVINCIAL, S.A.",
    "0114": "BANCO DEL CARIBE", "0115": "BANCO EXTERIOR",
    "0128": "BANCO CARONI", "0134": "BANESCO", "0151": "FONDO COMUN",
    "0156": "100% BANCO", "0157": "DELSUR", "0163": "BANCO DEL TESORO",
    "0166": "BANCO AGRICOLA DE VENEZUELA", "0168": "BANCRECER",
    "0169": "MI BANCO", "0172": "BANCAMIGA", "0174": "BANPLUS",
    "0175": "BANCO DIGITAL DE LOS TRABAJADORES", "0177": "BANCO BANFANB",
    "0191": "BANCO NACIONAL DE CREDITO (BNC)"
}

def obtener_banco_por_cuenta(nro_cuenta):
    cuenta_limpia = re.sub(r'\D', '', str(nro_cuenta))
    return DICCIONARIO_BANCOS.get(cuenta_limpia[:4], "OTRA ENTIDAD BANCARIA")

def limpiar_monto_venezuela(monto_str):
    if not monto_str: return 0.0
    m_limpio = re.sub(r'[^\d\.,]', '', str(monto_str)).strip()
    if not m_limpio: return 0.0
    if ',' in m_limpio and '.' in m_limpio:
        if m_limpio.rfind(',') > m_limpio.rfind('.'): 
            m_limpio = m_limpio.replace('.', '').replace(',', '.')
        else: 
            m_limpio = m_limpio.replace(',', '')
    elif ',' in m_limpio and '.' not in m_limpio:
        m_limpio = m_limpio.replace(',', '.')
    try: return float(m_limpio)
    except ValueError: return 0.0

def formatear_monto_venezuela(monto_float):
    txt = f"{monto_float:,.2f}"
    return txt.replace(',', 'X').replace('.', ',').replace('X', '.')

def aplicar_formato_tabla(table):
    table._tbl.tblPr.append(parse_xml(
        r'<w:tblBorders %s><w:top w:val="single" w:sz="4" w:space="0" w:color="D3D3D3"/><w:left w:val="none"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="D3D3D3"/><w:right w:val="none"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="E6E6E6"/><w:insideV w:val="none"/></w:tblBorders>' % nsdecls('w')
    ))

def sombrear_celda(cell, color_hex):
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>'))

# ==========================================
# 2. LÓGICA DE LOS MÓDULOS (SCRIPTS 1, 2 Y 3)
# ==========================================

def proceso_script_1(file_stream):
    doc_origen = Document(file_stream)
    
    def formatear_titulo_persona_1(nombre, identificador):
        nombre, identificador = nombre.strip().upper(), identificador.strip().upper()
        if identificador.startswith(('J', 'G')): return f"INSTRUMENTOS FINANCIEROS DE LA SOCIEDAD MERCANTIL {nombre}, RIF {identificador}:"
        primer_nombre = nombre.split()[0] if nombre.split() else ""
        if primer_nombre.endswith(('A', 'ITH', 'Y', 'IS', 'NID')) and not primer_nombre.endswith(('JUAN', 'ANGEL', 'JOSUE')):
            return f"INSTRUMENTOS FINANCIEROS DE LA CIUDADANA {nombre}, CÉDULA {identificador}:"
        return f"INSTRUMENTOS FINANCIEROS DEL CIUDADANO {nombre}, CÉDULA {identificador}:"

    lineas = []
    for p in doc_origen.paragraphs:
        if p.text.strip(): lineas.append(p.text.strip())
    for table in doc_origen.tables:
        for row in table.rows:
            textos_celda = [cell.text.strip() for cell in row.cells if cell.text.strip()]
            if textos_celda: lineas.append(",".join(textos_celda))

    titular_nombre, titular_id = "PERSONA EVALUADA", "DOCUMENTO"
    for l in lineas:
        m_tit = re.search(r'Persona Natural:\s*\n*([^,]+),([VEJG]\d+)', l, re.IGNORECASE)
        if m_tit:
            titular_nombre, titular_id = m_tit.group(1).strip(), m_tit.group(2).strip()

    cuentas_datos, recibidas_raw, enviadas_raw = [], [], []
    consolidado_por_anio = {"2025": {"cant_r": 0, "monto_r": 0.0, "cant_e": 0, "monto_e": 0.0}, "2026": {"cant_r": 0, "monto_r": 0.0, "cant_e": 0, "monto_e": 0.0}}

    for l in lineas:
        match_cuenta = re.search(r'\b(\d{20})\b', l)
        if match_cuenta:
            nro_cuenta = match_cuenta.group(1)
            cuentas_datos.append([obtener_banco_por_cuenta(nro_cuenta), nro_cuenta, "TITULAR"])
            continue

        if "TRANSFERENCIA RECIBIDA" in l.upper() or "TRANSFERENCIA ENVIADA" in l.upper():
            match_rif = re.search(r'\b([VEJG]\d{5,10})\b', l, re.IGNORECASE)
            if match_rif:
                rif_encontrado = match_rif.group(1).upper()
                match_monto = re.search(r'\"([\d\.,]+)\"|,\s*([\d\.,]+)\s*,', l)
                monto_str = match_monto.group(1) if (match_monto and match_monto.group(1)) else (match_monto.group(2) if match_monto else "")
                monto = limpiar_monto_venezuela(monto_str)
                anio_detectado = "2026"
                match_fecha = re.search(r'\b\d{1,2}/\d{1,2}/(2025|2026)\b', l)
                if match_fecha: anio_detectado = match_fecha.group(1)
                
                partes = l.split(rif_encontrado)
                texto_previo = partes[0].strip().rstrip(',')
                elementos_previos = texto_previo.split(',')
                nombre_origen = elementos_previos[-1].strip().replace('"', '') if elementos_previos else "SINFIRMA"
                if not nombre_origen or re.search(r'\d{2,4}', nombre_origen): nombre_origen = "SINFIRMA"

                registro = {"nombre": nombre_origen, "id": rif_encontrado, "cant": 1, "monto": monto}
                if "RECIBIDA" in l.upper():
                    recibidas_raw.append(registro)
                    if anio_detectado in consolidado_por_anio:
                        consolidado_por_anio[anio_detectado]["cant_r"] += 1
                        consolidado_por_anio[anio_detectado]["monto_r"] += monto
                else:
                    enviadas_raw.append(registro)
                    if anio_detectado in consolidado_por_anio:
                        consolidado_por_anio[anio_detectado]["cant_e"] += 1
                        consolidado_por_anio[anio_detectado]["monto_e"] += monto

    cuentas_unicas = []
    vistas = set()
    for c in cuentas_datos:
        if c[1] not in vistas:
            vistas.add(c[1])
            cuentas_unicas.append(c)

    def consolidar_tabla(lista_raw):
        agrupados = {}
        for item in lista_raw:
            clave = item["id"]
            if clave in agrupados:
                agrupados[clave]["cant"] += 1
                agrupados[clave]["monto"] += item["monto"]
            else: agrupados[clave] = item.copy()
        t_monto = sum(i["monto"] for i in agrupados.values())
        t_cant = sum(i["cant"] for i in agrupados.values())
        filas = []
        for i in agrupados.values():
            pct = (i["monto"] / t_monto * 100) if t_monto > 0 else 0.0
            filas.append([i["nombre"], i["id"], str(i["cant"]), formatear_monto_venezuela(i["monto"]), f"{pct:.2f}%".replace('.', ',')])
        filas.sort(key=lambda x: limpiar_monto_venezuela(x[3]), reverse=True)
        return filas, t_cant, t_monto

    rec_tab, c_r, m_r = consolidar_tabla(recibidas_raw)
    env_tab, c_e, m_e = consolidar_tabla(enviadas_raw)

    doc = Document()
    for section in doc.sections: section.top_margin = section.bottom_margin = section.left_margin = section.right_margin = Inches(1)
    doc.styles['Normal'].font.name, doc.styles['Normal'].font.size = 'Arial', Pt(10)

    p_t = doc.add_paragraph()
    r_t = p_t.add_run(formatear_titulo_persona_1(titular_nombre, titular_id))
    r_t.bold = True
    r_t.font.size = Pt(11)
    doc.add_paragraph()

    t1 = doc.add_table(rows=1, cols=3)
    aplicar_formato_tabla(t1)
    for idx, t_text in enumerate(['ENTIDADES BANCARIAS', 'NRO. CUENTA', 'TITULAR / FIRMANTE']):
        t1.cell(0, idx).text = t_text
        t1.cell(0, idx).paragraphs[0].runs[0].font.bold = True
        sombrear_celda(t1.cell(0, idx), "F2F2F2")
    for f in cuentas_unicas:
        row = t1.add_row().cells
        row[0].text, row[1].text, row[2].text = f[0], f[1], f[2]
    doc.add_paragraph()

    doc.add_paragraph().add_run("TRANSFERENCIAS ELECTRÓNICAS (CONSOLIDADAS) EN BOLÍVARES:").bold = True
    t2 = doc.add_table(rows=2, cols=5)
    aplicar_formato_tabla(t2)
    t2.cell(0, 0).text = "AÑO"
    t2.cell(0, 1).merge(t2.cell(0, 2)).text = "RECIBIDAS"
    t2.cell(0, 3).merge(t2.cell(0, 4)).text = "ENVIADAS"
    sub_h = ["", "CANTIDAD", "MONTO BS", "CANTIDAD", "MONTO BS"]
    for idx, text in enumerate(sub_h):
        if text: t2.cell(1, idx).text = text
    for r_idx in [0, 1]:
        for cell in t2.rows[r_idx].cells:
            if cell.text:
                cell.paragraphs[0].runs[0].font.bold = True
                sombrear_celda(cell, "F2F2F2")
    for anio in ["2025", "2026"]:
        d_anio = consolidado_por_anio[anio]
        r_dat = t2.add_row().cells
        r_dat[0].text, r_dat[1].text, r_dat[2].text = anio, str(d_anio["cant_r"]), formatear_monto_venezuela(d_anio["monto_r"])
        r_dat[3].text, r_dat[4].text = str(d_anio["cant_e"]), formatear_monto_venezuela(d_anio["monto_e"])
    r_tot = t2.add_row().cells
    r_tot[0].text, r_tot[1].text, r_tot[2].text = "TOTAL GENERAL", str(c_r), formatear_monto_venezuela(m_r)
    r_tot[3].text, r_tot[4].text = str(c_e), formatear_monto_venezuela(m_e)
    for cell in r_tot: cell.paragraphs[0].runs[0].font.bold = True
    doc.add_paragraph()

    def escribir_detallado(titulo, lineas_t, ct, mt):
        doc.add_paragraph().add_run(titulo).bold = True
        t = doc.add_table(rows=1, cols=5)
        aplicar_formato_tabla(t)
        for idx, text in enumerate(["NOMBRE O RAZON SOCIAL", "C.I O RIF", "Nº TRANSF", "MONTO", "%"]):
            t.cell(0, idx).text = text
            t.cell(0, idx).paragraphs[0].runs[0].font.bold = True
            sombrear_celda(t.cell(0, idx), "F2F2F2")
        for f in lineas_t:
            row = t.add_row().cells
            row[0].text, row[1].text, row[2].text, row[3].text, row[4].text = f[0], f[1], f[2], f[3], f[4]
        r_f = t.add_row().cells
        r_f[0].text, r_f[2].text, r_f[3].text, r_f[4].text = "TOTAL GENERAL", str(ct), formatear_monto_venezuela(mt), "100,00%"
        for cell in r_f:
            if cell.text: cell.paragraphs[0].runs[0].font.bold = True
        doc.add_paragraph()

    if rec_tab: escribir_detallado("TRANSFERENCIAS RECIBIDAS", rec_tab, c_r, m_r)
    if env_tab: escribir_detallado("TRANSFERENCIAS ENVIADAS", env_tab, c_e, m_e)

    return doc, f"Analisis_M1_{titular_id}.docx"


def proceso_script_2(file_stream):
    doc_origen = Document(file_stream)
    
    def formatear_titulo_persona_2(nombre, identificador):
        nombre, identificador = nombre.strip().upper(), identificador.strip().upper()
        if identificador.startswith(('J', 'G')): return f"INSTRUMENTOS FINANCIEROS DE LA SOCIEDAD MERCANTIL {nombre}, RIF {identificador}:"
        p_nom = nombre.split()[0] if nombre.split() else ""
        if p_nom.endswith(('A', 'ITH', 'Y', 'IS', 'NID')) and not p_nom.endswith(('JUAN', 'ANGEL', 'JOSUE')):
            return f"INSTRUMENTOS FINANCIEROS DE LA CIUDADANA {nombre}, CÉDULA {identificador}:"
        return f"INSTRUMENTOS FINANCIEROS DEL CIUDADANO {nombre}, CÉDULA {identificador}:"

    titular_nombre, titular_id = "PERSONA EVALUADA", "DOCUMENTO"
    for p in doc_origen.paragraphs:
        texto_p = p.text.upper()
        if "NOMBRE" in texto_p and ("IDENTIFIC" in texto_p or "CEDULA" in texto_p or "C.I" in texto_p):
            partes = [parte.strip() for parte in p.text.split(',')]
            for parte in partes:
                if parte.upper().startswith("NOMBRE"): titular_nombre = parte.split(maxsplit=1)[1].strip().upper()
                elif "IDENTIFIC" in parte.upper() or "CEDULA" in parte.upper() or "C.I" in parte.upper():
                    titular_id = parte.split(maxsplit=1)[1].strip().upper().replace('.', '').replace('-', '').replace(' ', '')
            break

    cuentas_datos, consolidado_datos, enviadas_raw, recibidas_raw = [], [], [], []
    orden_transferencias = 1 

    for table in doc_origen.tables:
        if not table.rows: continue
        encabezados = [cell.text.strip().upper().replace('\n', ' ') for cell in table.rows[0].cells]
        encabezados_unidos = " ".join(encabezados)

        if "NRO. CUENTA" in encabezados_unidos or "FIRMANTES" in encabezados_unidos:
            idx_cta = next((i for i, h in enumerate(encabezados) if "CUENTA" in h), -1)
            idx_firm = next((i for i, h in enumerate(encabezados) if "FIRMANTE" in h or "TITULAR" in h), -1)
            for row in table.rows[1:]:
                celdas = [c.text.strip() for c in row.cells]
                if len(celdas) > idx_cta and idx_cta != -1:
                    cuenta = re.sub(r'\D', '', celdas[idx_cta])
                    firm = celdas[idx_firm].strip() if (idx_firm != -1 and idx_firm < len(celdas)) else "TITULAR"
                    if not firm: firm = "TITULAR"
                    if len(cuenta) == 20: cuentas_datos.append([obtener_banco_por_cuenta(cuenta), cuenta, firm])
            continue

        if "TIPO" in encabezados_unidos and "CANTIDAD" in encabezados_unidos and "MONTO" in encabezados_unidos:
            for row in table.rows[1:]:
                celdas = [c.text.strip() for c in row.cells]
                if len(celdas) >= 3 and celdas[0]: consolidado_datos.append(celdas[:3])
            continue

        if "TIPO DE CLIENTE" in encabezados_unidos and "IDENTIFICACIÓN" in encabezados_unidos:
            idx_nom = next((i for i, h in enumerate(encabezados) if "NOMBRE" in h or "RAZÓN" in h), -1)
            idx_tip = next((i for i, h in enumerate(encabezados) if "TIPO" in h), -1)
            idx_ide = next((i for i, h in enumerate(encabezados) if "IDENTIFIC" in h), -1)
            idx_mon = next((i for i, h in enumerate(encabezados) if "MONTO" in h), -1)
            for row in table.rows[1:]:
                celdas = [c.text.strip() for c in row.cells]
                if len(celdas) > max(idx_nom, idx_tip, idx_ide, idx_mon) and "TOTAL" not in celdas[0].upper():
                    nombre, tipo_cl, identif, m_str = celdas[idx_nom].strip(), celdas[idx_tip].upper().strip(), celdas[idx_ide].strip(), celdas[idx_mon].strip()
                    if identif and tipo_cl:
                        ci_rif = f"{tipo_cl}{identif}".replace('-', '').replace('.', '').replace(' ', '')
                        reg = {"nombre": nombre, "id": ci_rif, "cant": 1, "monto": limpiar_monto_venezuela(m_str)}
                        if orden_transferencias == 1: enviadas_raw.append(reg)
                        else: recibidas_raw.append(reg)
            orden_transferencias += 1 
            continue

    def consolidar_tabla(lista_raw):
        agrupados = {}
        for item in lista_raw:
            clave = item["id"]
            if clave in agrupados:
                agrupados[clave]["cant"] += 1
                agrupados[clave]["monto"] += item["monto"]
            else: agrupados[clave] = item.copy()
        t_monto = sum(i["monto"] for i in agrupados.values())
        t_cant = sum(i["cant"] for i in agrupados.values())
        filas = []
        for i in agrupados.values():
            pct = (i["monto"] / t_monto * 100) if t_monto > 0 else 0.0
            filas.append([i["nombre"], i["id"], str(i["cant"]), formatear_monto_venezuela(i["monto"]), f"{pct:.2f}%".replace('.', ',')])
        filas.sort(key=lambda x: limpiar_monto_venezuela(x[3]), reverse=True)
        return filas, t_cant, t_monto

    doc = Document()
    for s in doc.sections: s.top_margin = s.bottom_margin = s.left_margin = s.right_margin = Inches(1)
    doc.styles['Normal'].font.name, doc.styles['Normal'].font.size = 'Arial', Pt(10)

    doc.add_paragraph().add_run(formatear_titulo_persona_2(titular_nombre, titular_id)).bold = True
    doc.add_paragraph()

    if cuentas_datos:
        t1 = doc.add_table(rows=1, cols=3)
        aplicar_formato_tabla(t1)
        for idx, text in enumerate(['ENTIDADES BANCARIAS', 'NRO. CUENTA', 'TITULAR / FIRMANTE']):
            t1.cell(0, idx).text = text
            t1.cell(0, idx).paragraphs[0].runs[0].font.bold = True
            sombrear_celda(t1.cell(0, idx), "F2F2F2")
        for f in cuentas_datos:
            row = t1.add_row().cells
            row[0].text, row[1].text, row[2].text = f[0], f[1], f[2]
        doc.add_paragraph()

    if consolidado_datos:
        doc.add_paragraph().add_run("TRANSFERENCIAS ELECTRÓNICAS (CONSOLIDADAS):").bold = True
        t2 = doc.add_table(rows=1, cols=3)
        aplicar_formato_tabla(t2)
        for idx, text in enumerate(["TIPO", "CANTIDAD", "MONTO"]):
            t2.cell(0, idx).text = text
            t2.cell(0, idx).paragraphs[0].runs[0].font.bold = True
            sombrear_celda(t2.cell(0, idx), "F2F2F2")
        for fila in consolidado_datos:
            r_dat = t2.add_row().cells
            r_dat[0].text, r_dat[1].text, r_dat[2].text = fila[0], fila[1], fila[2]
            if "TOTAL" in fila[0].upper():
                for cell in r_dat:
                    if cell.text: cell.paragraphs[0].runs[0].font.bold = True
        doc.add_paragraph()

    def escribir_detallado(titulo, lineas, c_t, m_t):
        doc.add_paragraph().add_run(titulo).bold = True
        t = doc.add_table(rows=1, cols=5)
        aplicar_formato_tabla(t)
        for idx, text in enumerate(["NOMBRE O RAZON SOCIAL", "C.I O RIF", "Nº TRANSF", "MONTO", "%"]):
            t.cell(0, idx).text = text
            t.cell(0, idx).paragraphs[0].runs[0].font.bold = True
            sombrear_celda(t.cell(0, idx), "F2F2F2")
        for f in lineas:
            row = t.add_row().cells
            row[0].text, row[1].text, row[2].text, row[3].text, row[4].text = f[0], f[1], f[2], f[3], f[4]
        r_f = t.add_row().cells
        r_f[0].text, r_f[2].text, r_f[3].text, r_f[4].text = "TOTAL GENERAL", str(c_t), formatear_monto_venezuela(m_t), "100,00%"
        for cell in r_f:
            if cell.text: cell.paragraphs[0].runs[0].font.bold = True
        doc.add_paragraph()

    if enviadas_raw:
        env_tab, c_e, m_e = consolidar_tabla(enviadas_raw)
        escribir_detallado("TRANSFERENCIAS ENVIADAS", env_tab, c_e, m_e)
    if recibidas_raw:
        rec_tab, c_r, m_r = consolidar_tabla(recibidas_raw)
        escribir_detallado("TRANSFERENCIAS RECIBIDAS", rec_tab, c_r, m_r)

    return doc, f"Analisis_M2_{titular_id}.docx"


def proceso_script_3(file_stream):
    doc_origen = Document(file_stream)
    
    def formatear_titulo_persona_3(nombre, identificador):
        nombre, identificador = nombre.strip().upper(), identificador.strip().upper()
        if identificador.startswith(('J', 'G')) or "DISTRIBUIDORA" in nombre or "C.A" in nombre:
            return f"INSTRUMENTOS FINANCIEROS DE LA SOCIEDAD MERCANTIL {nombre}, RIF {identificador}:"
        p_nom = nombre.split()[0] if nombre.split() else ""
        if p_nom.endswith(('A', 'ITH', 'Y', 'IS', 'NID')) and not p_nom.endswith(('JUAN', 'ANGEL', 'JOSUE')):
            return f"INSTRUMENTOS FINANCIEROS DE LA CIUDADANA {nombre}, CÉDULA {identificador}:"
        return f"INSTRUMENTOS FINANCIEROS DEL CIUDADANO {nombre}, CÉDULA {identificador}:"

    def extraer_anio_de_fila(celdas, anio_contexto):
        for c in celdas:
            text = str(c).strip()
            m_fecha_4d = re.search(r'\b\d{1,2}[/-]\d{1,2}[/-](202[4-9])\b|\b(202[4-9])[/-]\d{1,2}[/-]\d{1,2}\b', text)
            if m_fecha_4d: return int(m_fecha_4d.group(1) or m_fecha_4d.group(2))
            m_fecha_2d = re.search(r'\b\d{1,2}[/-]\d{1,2}[/-](2[4-9])\b', text)
            if m_fecha_2d: return 2000 + int(m_fecha_2d.group(1))
            m_anio_4d = re.search(r'\b(202[4-9])\b', text)
            if m_anio_4d: return int(m_anio_4d.group(1))
        return anio_contexto

    titular_nombre, titular_id = "PERSONA EVALUADA", "DOCUMENTO"
    for table in doc_origen.tables:
        for i, row in enumerate(table.rows):
            texto_linea = " ".join([c.text.strip().upper() for c in row.cells])
            if "NOMBRES Y APELLIDOS" in texto_linea or "PERSONA EVALUADA" in texto_linea or "NOMBRE O RAZÓN SOCIAL" in texto_linea:
                data_row = table.rows[i+1] if i+1 < len(table.rows) else row
                celdas_data = [c.text.strip().upper() for c in data_row.cells]
                for c in celdas_data:
                    match_id = re.search(r'\b[VJEG]-?\d{6,10}\b', c)
                    if match_id: titular_id = match_id.group(0).replace('-', '')
                if len(celdas_data) >= 3 and "NOMBRE" not in celdas_data[1]:
                    titular_nombre = celdas_data[1]
                    if titular_id == "DOCUMENTO": titular_id = celdas_data[2].replace('-', '')
                break
        if titular_nombre != "PERSONA EVALUADA": break

    cuentas_datos, enviadas_raw, recibidas_raw = [], [], []
    orden_transferencias = 1 

    for table in doc_origen.tables:
        if len(table.rows) < 2: continue
        head_text = " ".join([c.text.strip().upper() for r in table.rows[:2] for c in r.cells])
        anios_en_tabla = set()
        for r in table.rows:
            for c in r.cells:
                t_celda = c.text.strip()
                for a in re.findall(r'\b(202[4-9])\b', t_celda): anios_en_tabla.add(int(a))
                for a in re.findall(r'\b\d{1,2}[/-]\d{1,2}[/-](2[4-9])\b', t_celda): anios_en_tabla.add(2000 + int(a))
        
        match_h_4d = re.search(r'\b(202[4-9])\b', head_text)
        if match_h_4d: anio_contexto = int(match_h_4d.group(1))
        elif len(anios_en_tabla) == 1: anio_contexto = list(anios_en_tabla)[0]
        else: anio_contexto = list(anios_en_tabla)[0] if anios_en_tabla else 2025

        if "NRO. CUENTA" in head_text or "CUENTA" in head_text:
            idx_firm = next((i for i, h in enumerate(table.rows[0].cells) if "FIRMA" in h.text.upper() or "TITULAR" in h.text.upper()), -1)
            for row in table.rows[1:]:
                celdas = [c.text.strip() for c in row.cells]
                cuenta = next((re.sub(r'\D', '', c) for c in celdas if len(re.sub(r'\D', '', c)) == 20), None)
                if cuenta:
                    firmante = "TITULAR"
                    if idx_firm != -1 and idx_firm < len(celdas) and celdas[idx_firm]: firmante = celdas[idx_firm].strip().upper()
                    cuentas_datos.append([obtener_banco_por_cuenta(cuenta), cuenta, firmante])
            continue

        if ("TRANSFERENCIAS RECIBIDAS" in head_text and "TRANSFERENCIAS ENVIADAS" in head_text) or ("AÑO" in head_text and "RECIBIDAS" in head_text):
            for row in table.rows:
                celdas = [c.text.strip() for c in row.cells]
                if len(celdas) >= 5:
                    nombre = celdas[0].strip().upper()
                    if not nombre or "NOMBRE" in nombre or "TOTAL" in nombre or "AÑO" in nombre or "CANTIDAD" in nombre: continue
                    if nombre.isdigit() and len(nombre) == 4:
                        anio_fila = int(nombre)
                        c_rec = int(celdas[1]) if celdas[1].isdigit() else 0
                        m_rec = limpiar_monto_venezuela(celdas[2])
                        c_env = int(celdas[3]) if celdas[3].isdigit() else 0
                        m_env = limpiar_monto_venezuela(celdas[4])
                        if m_rec > 0 or c_rec > 0: recibidas_raw.append({"nombre": "CONSOLIDADO", "id": "S/I", "cant": c_rec, "monto": m_rec, "anio": anio_fila})
                        if m_env > 0 or c_env > 0: enviadas_raw.append({"nombre": "CONSOLIDADO", "id": "S/I", "cant": c_env, "monto": m_env, "anio": anio_fila})
                        continue
                    identif = celdas[1].strip().upper().replace('-', '').replace('.', '').replace(' ', '')
                    if not re.search(r'\d', identif): continue
                    m_rec = limpiar_monto_venezuela(celdas[3])
                    m_env = limpiar_monto_venezuela(celdas[5]) if len(celdas) > 5 else 0.0
                    c_rec = int(celdas[2]) if celdas[2].isdigit() else 1
                    c_env = int(celdas[4]) if len(celdas) > 4 and celdas[4].isdigit() else 1
                    anio_fila = extraer_anio_de_fila(celdas, anio_contexto)
                    if m_rec > 0: recibidas_raw.append({"nombre": nombre, "id": identif, "cant": c_rec, "monto": m_rec, "anio": anio_fila})
                    if m_env > 0: enviadas_raw.append({"nombre": nombre, "id": identif, "cant": c_env, "monto": m_env, "anio": anio_fila})
            continue

        if "TIPO DE CLIENTE" in head_text and "IDENTIFICACIÓN" in head_text:
            idx_nom = next((i for i, h in enumerate(table.rows[0].cells) if "NOMBRE" in h.text.upper() or "RAZÓN" in h.text.upper()), -1)
            idx_tip = next((i for i, h in enumerate(table.rows[0].cells) if "TIPO" in h.text.upper()), -1)
            idx_ide = next((i for i, h in enumerate(table.rows[0].cells) if "IDENTIFIC" in h.text.upper()), -1)
            idx_mon = next((i for i, h in enumerate(table.rows[0].cells) if "MONTO" in h.text.upper()), -1)
            is_recibidas = "RECIBIDA" in head_text or orden_transferencias == 2
            for row in table.rows[1:]:
                celdas = [c.text.strip() for c in row.cells]
                if len(celdas) > max(idx_nom, idx_tip, idx_ide, idx_mon) and idx_nom != -1 and idx_mon != -1:
                    nombre = celdas[idx_nom].strip().upper()
                    if "TOTAL" in nombre or not nombre: continue
                    tipo = celdas[idx_tip].strip().upper() if idx_tip != -1 else ""
                    ide = celdas[idx_ide].strip().upper().replace('-', '').replace('.', '').replace(' ', '')
                    ci_rif = f"{tipo}{ide}" if tipo else ide
                    monto = limpiar_monto_venezuela(celdas[idx_mon])
                    anio_fila = extraer_anio_de_fila(celdas, anio_contexto)
                    if monto > 0:
                        reg = {"nombre": nombre, "id": ci_rif, "cant": 1, "monto": monto, "anio": anio_fila}
                        if is_recibidas: recibidas_raw.append(reg)
                        else: enviadas_raw.append(reg)
            orden_transferencias = 2 
            continue

    datos_consolidado_estructurado = {}
    for r in recibidas_raw:
        anio = r.get("anio") or 2025
        if anio not in datos_consolidado_estructurado: datos_consolidado_estructurado[anio] = {'rec_c': 0, 'rec_m': 0.0, 'env_c': 0, 'env_m': 0.0}
        datos_consolidado_estructurado[anio]['rec_c'] += r['cant']
        datos_consolidado_estructurado[anio]['rec_m'] += r['monto']
    for e in enviadas_raw:
        anio = e.get("anio") or 2025
        if anio not in datos_consolidado_estructurado: datos_consolidado_estructurado[anio] = {'rec_c': 0, 'rec_m': 0.0, 'env_c': 0, 'env_m': 0.0}
        datos_consolidado_estructurado[anio]['env_c'] += e['cant']
        datos_consolidado_estructurado[anio]['env_m'] += e['monto']

    def consolidar_tabla(lista_raw):
        agrupados = {}
        for item in lista_raw:
            clave = item["id"]
            if clave in agrupados:
                agrupados[clave]["cant"] += item["cant"]
                agrupados[clave]["monto"] += item["monto"]
                if not agrupados[clave]["nombre"] and item["nombre"]: agrupados[clave]["nombre"] = item["nombre"]
            else: agrupados[clave] = item.copy()
        t_monto = sum(i["monto"] for i in agrupados.values())
        t_cant = sum(i["cant"] for i in agrupados.values())
        filas = []
        for i in agrupados.values():
            pct = (i["monto"] / t_monto * 100) if t_monto > 0 else 0.0
            filas.append([i["nombre"], i["id"], str(i["cant"]), formatear_monto_venezuela(i["monto"]), f"{pct:.2f}%".replace('.', ',')])
        filas.sort(key=lambda x: limpiar_monto_venezuela(x[3]), reverse=True)
        return filas, t_cant, t_monto

    rec_tab, c_r, m_r = consolidar_tabla([i for i in recibidas_raw if i["id"] != "S/I"])
    env_tab, c_e, m_e = consolidar_tabla([i for i in enviadas_raw if i["id"] != "S/I"])

    doc = Document()
    for s in doc.sections: s.top_margin = s.bottom_margin = s.left_margin = s.right_margin = Inches(1)
    doc.styles['Normal'].font.name, doc.styles['Normal'].font.size = 'Arial', Pt(10)

    doc.add_paragraph().add_run(formatear_titulo_persona_3(titular_nombre, titular_id)).bold = True
    doc.add_paragraph()

    if cuentas_datos:
        t1 = doc.add_table(rows=1, cols=3)
        aplicar_formato_tabla(t1)
        for idx, text in enumerate(['ENTIDADES BANCARIAS', 'NRO. CUENTA', 'TITULAR / FIRMANTE']):
            t1.cell(0, idx).text = text
            t1.cell(0, idx).paragraphs[0].runs[0].font.bold = True
            sombrear_celda(t1.cell(0, idx), "F2F2F2")
        vistas = set()
        for f in cuentas_datos:
            if f[1] in vistas: continue
            vistas.add(f[1])
            row = t1.add_row().cells
            row[0].text, row[1].text, row[2].text = f[0], f[1], f[2]
        doc.add_paragraph()

    if datos_consolidado_estructurado:
        doc.add_paragraph().add_run("TRANSFERENCIAS ELECTRÓNICAS: (CONSOLIDADO)").bold = True
        t = doc.add_table(rows=2, cols=5)
        aplicar_formato_tabla(t)
        cell_anio_0 = t.cell(0, 0)
        cell_anio_0.text = "AÑO"
        cell_anio_0.merge(t.cell(1, 0))
        cell_anio_0.paragraphs[0].runs[0].font.bold = True
        cell_anio_0.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        sombrear_celda(cell_anio_0, "F2F2F2")
        
        cell_rec_0 = t.cell(0, 1)
        cell_rec_0.text = "RECIBIDAS"
        cell_rec_0.merge(t.cell(0, 2))
        cell_rec_0.paragraphs[0].runs[0].font.bold = True
        cell_rec_0.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        sombrear_celda(cell_rec_0, "F2F2F2")
        
        cell_env_0 = t.cell(0, 3)
        cell_env_0.text = "ENVIADAS"
        cell_env_0.merge(t.cell(0, 4))
        cell_env_0.paragraphs[0].runs[0].font.bold = True
        cell_env_0.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        sombrear_celda(cell_env_0, "F2F2F2")
        
        sub_headers = ["", "CANTIDAD", "MONTO (Bs.)", "CANTIDAD", "MONTO (Bs.)"]
        for i in range(1, 5):
            t.cell(1, i).text = sub_headers[i]
            t.cell(1, i).paragraphs[0].runs[0].font.bold = True
            t.cell(1, i).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            sombrear_celda(t.cell(1, i), "F2F2F2")
            
        tot_rc, tot_rm, tot_ec, tot_em = 0, 0.0, 0, 0.0
        for anio in sorted(datos_consolidado_estructurado.keys()):
            d = datos_consolidado_estructurado[anio]
            fila = t.add_row().cells
            fila[0].text, fila[1].text, fila[2].text = str(anio), str(d['rec_c']), formatear_monto_venezuela(d['rec_m'])
            fila[3].text, fila[4].text = str(d['env_c']), formatear_monto_venezuela(d['env_m'])
            fila[0].paragraphs[0].alignment = fila[1].paragraphs[0].alignment = fila[3].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            tot_rc += d['rec_c']; tot_rm += d['rec_m']; tot_ec += d['env_c']; tot_em += d['env_m']
        
        r_total = t.add_row().cells
        r_total[0].paragraphs[0].add_run("TOTAL GENERAL").bold = True
        r_total[1].paragraphs[0].add_run(str(tot_rc)).bold = True
        r_total[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_total[2].paragraphs[0].add_run(formatear_monto_venezuela(tot_rm)).bold = True
        r_total[3].paragraphs[0].add_run(str(tot_ec)).bold = True
        r_total[3].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_total[4].paragraphs[0].add_run(formatear_monto_venezuela(tot_em)).bold = True
        doc.add_paragraph()

    def escribir_detallado(titulo, lineas_t, ct, mt):
        doc.add_paragraph().add_run(titulo).bold = True
        t = doc.add_table(rows=1, cols=5)
        aplicar_formato_tabla(t)
        for idx, text in enumerate(["NOMBRE O RAZÓN SOCIAL", "C.I O RIF", "Nº TRANSF", "MONTO", "%"]):
            t.cell(0, idx).text = text
            t.cell(0, idx).paragraphs[0].runs[0].font.bold = True
            sombrear_celda(t.cell(0, idx), "F2F2F2")
        for f in lineas_t:
            row = t.add_row().cells
            row[0].text, row[1].text, row[2].text, row[3].text, row[4].text = f[0], f[1], f[2], f[3], f[4]
        
        r_f = t.add_row().cells
        r_f[0].paragraphs[0].add_run("TOTAL GENERAL").bold = True
        r_f[2].paragraphs[0].add_run(str(ct)).bold = True
        r_f[2].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_f[3].paragraphs[0].add_run(formatear_monto_venezuela(mt)).bold = True
        r_f[4].paragraphs[0].add_run("100,00%").bold = True
        doc.add_paragraph()

    if rec_tab: escribir_detallado("TRANSFERENCIAS RECIBIDAS", rec_tab, c_r, m_r)
    if env_tab: escribir_detallado("TRANSFERENCIAS ENVIADAS", env_tab, c_e, m_e)

    return doc, f"Analisis_M3_Completo_{titular_id}.docx"


# ==========================================
# 3. RUTAS DEL SERVIDOR WEB (FLASK)
# ==========================================

@app.route('/')
def index():
    # Renderiza la interfaz HTML (el código del frontend futurista)
    return render_template('index.html')

@app.route('/ejecutar/<int:script_id>', methods=['POST'])
def ejecutar(script_id):
    # 1. Verificar que el usuario subió un archivo
    if 'file' not in request.files:
        return "No se encontró el archivo.", 400
    file = request.files['file']
    if file.filename == '':
        return "No seleccionaste ningún documento.", 400

    # 2. Elegir qué script ejecutar basado en el botón que presionó
    try:
        if script_id == 1:
            doc_procesado, nombre_archivo = proceso_script_1(file)
        elif script_id == 2:
            doc_procesado, nombre_archivo = proceso_script_2(file)
        elif script_id == 3:
            doc_procesado, nombre_archivo = proceso_script_3(file)
        else:
            return "Script no válido", 400

        # 3. Guardar el nuevo documento en memoria (Buffer) para no ocupar disco
        target = io.BytesIO()
        doc_procesado.save(target)
        target.seek(0)

        # 4. Devolver el documento al usuario para que se descargue automáticamente
        return send_file(target, as_attachment=True, download_name=nombre_archivo)
        
    except Exception as e:
        return f"Error procesando el documento: {str(e)}", 500

if __name__ == '__main__':
    app.run(debug=True)