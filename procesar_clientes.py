"""
procesar_clientes.py
====================
Lee la herramienta Excel, llama a la API de evaluación crediticia,
genera un PDF por cliente y guarda el resultado en la hoja Historial.

Uso:
    python procesar_clientes.py herramienta_credito.xlsx

Requisitos:
    pip install openpyxl reportlab requests
"""

import sys
import os
import requests
from datetime import datetime, date
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

from reportlab.lib.pagesizes import letter
from reportlab.lib.units import cm
from reportlab.lib import colors
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table,
    TableStyle, HRFlowable
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_JUSTIFY

# =====================================================
# CONFIGURACIÓN
# =====================================================
API_URL    = "http://127.0.0.1:8000/credit/evaluate"
OUTPUT_DIR = "resultados_credito"

# Estilos para historial
thin = Side(style="thin", color="BFBFBF")
border_thin = Border(left=thin, right=thin, top=thin, bottom=thin)

# =====================================================
# LEER DATOS DEL FORMULARIO
# Hoja "Ingresar Cliente" — celdas fijas
# =====================================================
CELDAS = {
    "numero_documento":                 "E6",
    "nombre_solicitante":               "E7",
    "tipo_cliente":                     "E8",
    "pagador":                          "E11",
    "antiguedad_laboral_anios":         "E12",
    "antiguedad_laboral_meses_adic":    "E13",
    "ingreso_bruto_mensual":            "E18",
    "monto_solicitado":                 "E16",
    "plazo_meses_solicitado":           "E17",
    "nom_ingreso_bruto":                "E21",
    "nom_descuentos_ley":               "E22",
    "nom_otros_desc":                   "E23",
    "nom_ingreso_neto":                 "E24",
    "nom_pagador":                      "E11",
    "fecha_nacimiento":                 "E27",
    "score_dc":                         "E30",
    "mora_dias":                        "E31",
    "oblig_mora":                       "E32",
    "castigos":                         "E33",
    "normalizacion":                    "E34",
}

def leer_formulario(ruta_excel: str) -> dict:
    # data_only=True para leer valores calculados de las celdas
    # NO retornamos este wb — usarlo para guardar borraría las fórmulas
    wb_leer = load_workbook(ruta_excel, data_only=True)
    ws = wb_leer["Solicitud de Crédito"]

    def get(celda):
        return ws[celda].value

    c = {}
    for campo, celda in CELDAS.items():
        c[campo] = get(celda)

    wb_leer.close()

    # Validar campos obligatorios
    obligatorios = [
        "numero_documento", "tipo_cliente", "pagador",
        "antiguedad_laboral_anios", "ingreso_bruto_mensual",
        "monto_solicitado", "plazo_meses_solicitado",
        "nom_ingreso_bruto", "nom_descuentos_ley",
        "nom_ingreso_neto", "nom_pagador", "fecha_nacimiento"
    ]
    faltantes = [f for f in obligatorios if not c.get(f)]
    if faltantes:
        print(f"\n  ❌ Campos obligatorios vacíos: {', '.join(faltantes)}")
        print("     Complete el formulario y vuelva a ejecutar.\n")
        sys.exit(1)

    # Abrir de nuevo SIN data_only para conservar las fórmulas al guardar
    wb_guardar = load_workbook(ruta_excel)
    return c, wb_guardar


def construir_payload(c: dict) -> dict:
    # Normalizar fecha
    fecha = c["fecha_nacimiento"]
    if hasattr(fecha, "strftime"):
        fecha = fecha.strftime("%Y-%m-%d")
    else:
        fecha = str(fecha).strip()

    return {
        "numero_documento":         str(c["numero_documento"]).strip(),
        "nombre_solicitante":        str(c["nombre_solicitante"]).strip() if c.get("nombre_solicitante") else None,
        "tipo_cliente":             str(c["tipo_cliente"]).strip().upper(),
        "pagador":                  str(c["pagador"]).strip(),
        "ingreso_bruto_mensual":    float(c["ingreso_bruto_mensual"]),
        "antiguedad_laboral_anios": int(c["antiguedad_laboral_anios"]),
        "antiguedad_laboral_meses_adicionales": int(c["antiguedad_laboral_meses_adic"]) if c["antiguedad_laboral_meses_adic"] else None,
        "monto_solicitado":         float(c["monto_solicitado"]),
        "plazo_meses_solicitado":   int(c["plazo_meses_solicitado"]),
        "datos_manuales": {
            "nomina": {
                "ingreso_bruto":     float(c["nom_ingreso_bruto"]),
                "descuentos_ley":    float(c["nom_descuentos_ley"]),
                "otros_descuentos":  float(c["nom_otros_desc"]) if c["nom_otros_desc"] else 0,
                "ingreso_neto":      float(c["nom_ingreso_neto"]),
                "pagador_detectado": str(c["nom_pagador"]).strip(),
            },
            "identidad": {
                "fecha_nacimiento": fecha,
            },
            "datacredito": {
                "score_datacredito":        int(c["score_dc"]) if c["score_dc"] else None,
                "mora_historica_dias":       int(c["mora_dias"]) if c["mora_dias"] else 0,
                "numero_obligaciones_mora":  int(c["oblig_mora"]) if c["oblig_mora"] else 0,
                "castigos_historicos":       str(c["castigos"]).upper() == "TRUE" if c["castigos"] else False,
                "normalizacion_reciente":    str(c["normalizacion"]).upper() == "TRUE" if c["normalizacion"] else False,
            }
        }
    }


# =====================================================
# GUARDAR EN HISTORIAL
# =====================================================

def guardar_historial(wb, cliente: dict, resultado: dict, pdf_ok: bool):
    ws = wb["Historial"]

    # Encontrar primera fila vacía por columna A (Fecha) — siempre tiene valor
    fila = 5
    while ws.cell(row=fila, column=1).value is not None:
        fila += 1

    decision_obj = resultado.get("decision", {})
    score_final  = resultado.get("score_final", {})
    variables    = resultado.get("variables_modelo", {})
    aprobado     = decision_obj.get("aprobado", False)
    banda        = score_final.get("banda_riesgo", "N/A")
    decision_txt = "APROBADO" if aprobado else (
        "REVISIÓN" if banda == "C" else "RECHAZADO"
    )

    # Color de fila según decisión
    if aprobado:
        bg = "E2EFDA"  # verde claro
    elif banda == "C":
        bg = "FFF2CC"  # amarillo
    else:
        bg = "FCE4D6"  # rojo claro

    # Orden debe coincidir EXACTAMENTE con headers del Historial:
    # A=Fecha, B=N°Doc, C=Nombre, D=Tipo, E=Pagador, F=Ingreso Neto,
    # G=Score, H=Banda, I=Decisión, J=Monto Aprobado, K=Tasa E.A.,
    # L=Plazo, M=Cuota, N=% Descuento, O=Mora (días), P=Edad,
    # Q=Motivo Rechazo, R=PDF
    valores = [
        datetime.now().strftime("%Y-%m-%d %H:%M"),          # A Fecha
        str(cliente["numero_documento"]),                    # B N° Documento
        str(cliente.get("nombre_solicitante") or ""),        # C Nombre
        str(cliente.get("tipo_cliente", "")),                # D Tipo
        str(cliente.get("nom_pagador", "")),                 # E Pagador
        variables.get("ingreso_neto_mensual", 0),            # F Ingreso Neto
        resultado.get("score_base", {}).get("score_base", 0),# G Score
        banda,                                               # H Banda
        decision_txt,                                        # I Decisión
        decision_obj.get("monto_aprobado") or 0,             # J Monto Aprobado
        round((1 + (decision_obj.get("tasa_interes_mensual") or 0)) ** 12 - 1, 6),  # K Tasa E.A.
        decision_obj.get("plazo_meses") or 0,                # L Plazo
        decision_obj.get("couta_mensual") or 0,              # M Cuota
        f"{variables.get('porcentaje_descuento_nomina', 0)*100:.1f}%",  # N % Descuento
        variables.get("mora_historica_dias", 0),             # O Mora (días)
        variables.get("edad", 0),                            # P Edad
        decision_obj.get("motivo_rechazo") or "",            # Q Motivo Rechazo
        "✅ Sí" if pdf_ok else "❌ No",                      # R PDF
    ]

    formatos = [
        None,     # A Fecha
        None,     # B N° Documento
        None,     # C Nombre
        None,     # D Tipo
        None,     # E Pagador
        "#,##0",  # F Ingreso Neto
        "0",      # G Score
        None,     # H Banda
        None,     # I Decisión
        "#,##0",  # J Monto Aprobado
        "0.00%",  # K Tasa E.A.
        "0",      # L Plazo
        "#,##0",  # M Cuota
        None,     # N % Descuento
        "0",      # O Mora (días)
        "0",      # P Edad
        None,     # Q Motivo Rechazo
        None,     # R PDF
    ]

    for i, (val, fmt) in enumerate(zip(valores, formatos), start=1):
        c = ws.cell(row=fila, column=i, value=val)
        c.font      = Font(name="Arial", size=9)
        c.fill      = PatternFill("solid", fgColor=bg)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border    = border_thin
        if fmt:
            c.number_format = fmt

    ws.row_dimensions[fila].height = 18


# =====================================================
# TABLA DE AMORTIZACIÓN
# =====================================================
def calcular_amortizacion(monto: float, tasa_anual: float, plazo_meses: int) -> list:
    tasa_mensual = tasa_anual / 12
    if tasa_mensual == 0:
        cuota = monto / plazo_meses
    else:
        cuota = monto * (tasa_mensual * (1 + tasa_mensual) ** plazo_meses) / \
                ((1 + tasa_mensual) ** plazo_meses - 1)
    saldo = monto
    tabla = []
    for mes in range(1, plazo_meses + 1):
        interes = saldo * tasa_mensual
        capital = cuota - interes
        saldo  -= capital
        if saldo < 0: saldo = 0
        tabla.append({"mes": mes, "cuota": round(cuota, 0),
                       "capital": round(capital, 0),
                       "interes": round(interes, 0),
                       "saldo": round(saldo, 0)})
    return tabla


# =====================================================
# GENERAR PDF
# =====================================================
def generar_pdf(cliente: dict, resultado: dict, ruta_pdf: str):
    doc = SimpleDocTemplate(ruta_pdf, pagesize=letter,
        rightMargin=2*cm, leftMargin=2*cm,
        topMargin=2*cm, bottomMargin=2*cm)

    styles = getSampleStyleSheet()

    s_titulo = ParagraphStyle("titulo", parent=styles["Normal"],
        fontSize=16, fontName="Helvetica-Bold",
        textColor=colors.HexColor("#1F3864"), alignment=TA_CENTER, spaceAfter=4)
    s_sub = ParagraphStyle("sub", parent=styles["Normal"],
        fontSize=10, fontName="Helvetica",
        textColor=colors.HexColor("#595959"), alignment=TA_CENTER, spaceAfter=12)
    s_sec = ParagraphStyle("sec", parent=styles["Normal"],
        fontSize=11, fontName="Helvetica-Bold",
        textColor=colors.HexColor("#1F3864"), spaceBefore=12, spaceAfter=4)
    s_body = ParagraphStyle("body", parent=styles["Normal"],
        fontSize=10, fontName="Helvetica", leading=16,
        alignment=TA_JUSTIFY, spaceAfter=8)
    s_ok = ParagraphStyle("ok", parent=styles["Normal"],
        fontSize=14, fontName="Helvetica-Bold",
        textColor=colors.HexColor("#1E6B32"), alignment=TA_CENTER, spaceBefore=8, spaceAfter=8)
    s_no = ParagraphStyle("no", parent=styles["Normal"],
        fontSize=14, fontName="Helvetica-Bold",
        textColor=colors.HexColor("#C00000"), alignment=TA_CENTER, spaceBefore=8, spaceAfter=8)
    s_rev = ParagraphStyle("rev", parent=styles["Normal"],
        fontSize=14, fontName="Helvetica-Bold",
        textColor=colors.HexColor("#C07000"), alignment=TA_CENTER, spaceBefore=8, spaceAfter=8)
    s_pie = ParagraphStyle("pie", parent=styles["Normal"],
        fontSize=7, fontName="Helvetica-Oblique",
        textColor=colors.HexColor("#808080"), alignment=TA_CENTER)
    s_info = ParagraphStyle("info", parent=styles["Normal"],
        fontSize=8, fontName="Helvetica-Oblique",
        textColor=colors.HexColor("#595959"), alignment=TA_CENTER, spaceAfter=6)
    s_nota = ParagraphStyle("nota", parent=styles["Normal"],
        fontSize=9, fontName="Helvetica-Oblique",
        textColor=colors.HexColor("#C07000"), alignment=TA_LEFT, spaceAfter=4)

    decision_obj = resultado.get("decision", {})
    score_final  = resultado.get("score_final", {})
    variables    = resultado.get("variables_modelo", {})
    detalle      = resultado.get("detalle_score", {})
    aprobado     = decision_obj.get("aprobado", False)
    banda        = score_final.get("banda_riesgo", "N/A")
    score        = resultado.get("score_base", {}).get("score_base", 0)
    decision_txt = "APROBADO" if aprobado else ("EN REVISION" if banda == "C" else "RECHAZADO")

    story = []

    # ── Encabezado ───────────────────────────────────
    story.append(Paragraph("CARTA DE DECISION CREDITICIA", s_titulo))
    story.append(Paragraph(
        f"Fecha: {datetime.now().strftime('%d de %B de %Y')}  |  "
        f"{cliente.get('nombre_solicitante') or 'Documento: ' + str(cliente['numero_documento'])}",
        s_sub))
    story.append(HRFlowable(width="100%", thickness=2,
        color=colors.HexColor("#1F3864"), spaceAfter=12))

    # ── Datos del solicitante ────────────────────────
    story.append(Paragraph("DATOS DEL SOLICITANTE", s_sec))

    s_lbl = ParagraphStyle("tbl_lbl", parent=styles["Normal"],
        fontSize=9, fontName="Helvetica-Bold",
        textColor=colors.HexColor("#1F3864"), leading=12)
    s_val = ParagraphStyle("tbl_val", parent=styles["Normal"],
        fontSize=9, fontName="Helvetica",
        textColor=colors.HexColor("#1F2937"), leading=12)

    def P(txt, lbl=False):
        return Paragraph(str(txt), s_lbl if lbl else s_val)

    data_sol = [
        [P("N° Documento", True), P(str(cliente["numero_documento"])),
         P("Tipo Cliente", True), P(str(cliente.get("tipo_cliente","")))],
        [P("Pagador", True), P(str(cliente.get("nom_pagador",""))),
         P("Antigüedad", True), P(f"{cliente.get('antiguedad_laboral_anios',0)} años")],
        [P("Monto Solicitado", True), P(f"$ {float(cliente.get('monto_solicitado',0)):,.0f}"),
         P("Plazo Solicitado", True), P(f"{cliente.get('plazo_meses_solicitado',0)} meses")],
        [P("Ingreso Neto", True), P(f"$ {variables.get('ingreso_neto_mensual',0):,.0f}"),
         P("Edad", True), P(f"{variables.get('edad','-')} años")],
    ]
    t_sol = Table(data_sol, colWidths=[3.8*cm, 5.45*cm, 3.8*cm, 5.45*cm])
    t_sol.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,-1), colors.HexColor("#F7FBFF")),
        ("BACKGROUND", (0,0), (0,-1), colors.HexColor("#D6E4F0")),
        ("BACKGROUND", (2,0), (2,-1), colors.HexColor("#D6E4F0")),
        ("GRID",       (0,0), (-1,-1), 0.5, colors.HexColor("#BFBFBF")),
        ("LEFTPADDING",   (0,0), (-1,-1), 6),
        ("RIGHTPADDING",  (0,0), (-1,-1), 6),
        ("TOPPADDING",    (0,0), (-1,-1), 5),
        ("BOTTOMPADDING", (0,0), (-1,-1), 5),
        ("VALIGN", (0,0), (-1,-1), "TOP"),
    ]))
    story.append(t_sol)

    # ── Resultado ────────────────────────────────────
    story.append(Paragraph("RESULTADO DE LA EVALUACIÓN", s_sec))
    if aprobado:
        story.append(Paragraph(f"SOLICITUD {decision_txt}", s_ok))
    elif banda == "C":
        story.append(Paragraph(f"SOLICITUD {decision_txt}", s_rev))
    else:
        story.append(Paragraph(f"SOLICITUD {decision_txt}", s_no))

    data_res = [
        [P("Score Obtenido", True), P(f"{score} / 1000"),
         P("Banda de Riesgo", True), P(str(banda))],
        [P("% Descuento Nómina", True), P(f"{variables.get('porcentaje_descuento_nomina',0)*100:.1f}%"),
         P("Score Datacredito", True), P(str(variables.get('score_datacredito','N/A')))],
        [P("Mora Histórica", True), P(f"{variables.get('mora_historica_dias',0)} días"),
         P("Plazo Evaluado", True), P(f"{variables.get('plazo_meses',0)} meses")],
    ]
    t_res = Table(data_res, colWidths=[3.8*cm, 5.45*cm, 3.8*cm, 5.45*cm])
    t_res.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,-1), colors.HexColor("#F7FBFF")),
        ("BACKGROUND", (0,0), (0,-1), colors.HexColor("#D6E4F0")),
        ("BACKGROUND", (2,0), (2,-1), colors.HexColor("#D6E4F0")),
        ("GRID",       (0,0), (-1,-1), 0.5, colors.HexColor("#BFBFBF")),
        ("LEFTPADDING",   (0,0), (-1,-1), 6),
        ("RIGHTPADDING",  (0,0), (-1,-1), 6),
        ("TOPPADDING",    (0,0), (-1,-1), 5),
        ("BOTTOMPADDING", (0,0), (-1,-1), 5),
        ("VALIGN", (0,0), (-1,-1), "TOP"),
    ]))
    story.append(t_res)

    # ── Detalle del score ────────────────────────────
    if detalle:
        story.append(Paragraph("DETALLE DEL SCORE", s_sec))

        nombres = {
            "score_bucket":     "Score Datacredito",
            "mora_bucket":      "Mora Histórica",
            "descuento_bucket": "% Descuento Nómina",
            "ingreso_bucket":   "Ingreso (SMMLV)",
            "antiguedad_bucket":"Antigüedad Laboral",
        }
        s_det_h = ParagraphStyle("det_h", parent=styles["Normal"],
            fontSize=9, fontName="Helvetica-Bold", textColor=colors.white,
            alignment=TA_CENTER, leading=11)
        s_det_c = ParagraphStyle("det_c", parent=styles["Normal"],
            fontSize=9, fontName="Helvetica", textColor=colors.HexColor("#374151"),
            leading=12)
        s_det_n = ParagraphStyle("det_n", parent=styles["Normal"],
            fontSize=9, fontName="Helvetica", textColor=colors.HexColor("#374151"),
            alignment=TA_CENTER, leading=12)

        h_det = [[Paragraph("Variable", s_det_h),
                  Paragraph("Bucket", s_det_h),
                  Paragraph("Puntos", s_det_h)]]
        total_pts = 0
        for key, val in detalle.items():
            nombre = nombres.get(key, key)
            bucket = val.get("bucket", "-")
            puntos = val.get("puntos", 0)
            total_pts += puntos
            h_det.append([Paragraph(nombre, s_det_c),
                           Paragraph(bucket, s_det_n),
                           Paragraph(str(puntos), s_det_n)])
        h_det.append([Paragraph("", s_det_c),
                       Paragraph("TOTAL", ParagraphStyle("tot", parent=styles["Normal"],
                           fontSize=9, fontName="Helvetica-Bold",
                           textColor=colors.HexColor("#1F3864"), alignment=TA_CENTER)),
                       Paragraph(str(total_pts), ParagraphStyle("totn", parent=styles["Normal"],
                           fontSize=10, fontName="Helvetica-Bold",
                           textColor=colors.HexColor("#1F3864"), alignment=TA_CENTER))])

        t_det = Table(h_det, colWidths=[6.5*cm, 6.5*cm, 4*cm])
        ts_det = TableStyle([
            ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#1F3864")),
            ("TEXTCOLOR", (0,0), (-1,0), colors.white),
            ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
            ("FONTSIZE", (0,0), (-1,-1), 9),
            ("ALIGN", (2,0), (2,-1), "CENTER"),
            ("GRID", (0,0), (-1,-1), 0.4, colors.HexColor("#BFBFBF")),
            ("PADDING", (0,0), (-1,-1), 5),
            ("BACKGROUND", (0,-1), (-1,-1), colors.HexColor("#D6E4F0")),
            ("FONTNAME", (0,-1), (-1,-1), "Helvetica-Bold"),
        ])
        for i in range(1, len(h_det)-1):
            bg = colors.HexColor("#F7FBFF") if i % 2 == 0 else colors.white
            ts_det.add("BACKGROUND", (0,i), (-1,i), bg)
        t_det.setStyle(ts_det)
        story.append(t_det)

    # ── Concepto escrito ────────────────────────────
    story.append(Paragraph("CONCEPTO DE LA DECISIÓN", s_sec))
    doc_num  = str(cliente.get("numero_documento",""))
    nombre   = cliente.get("nombre_solicitante") or f"con documento N {doc_num}"
    ing_fmt  = f"$ {variables.get('ingreso_neto_mensual',0):,.0f}"

    if aprobado:
        tasa_concepto = decision_obj.get("tasa_interes_mensual", 0)
        tasa_ea = (1 + tasa_concepto) ** 12 - 1 if tasa_concepto else 0
        story.append(Paragraph(
            f"Luego de efectuado el analisis integral del perfil financiero del solicitante "
            f"<b>{nombre}</b>, el Motor de Scoring Crediticio ha determinado la "
            f"<b>APROBACION</b> de la solicitud de crédito por libranza. "
            f"El solicitante obtuvo un score de <b>{score} puntos</b> sobre 1.000, "
            f"ubicandose en la banda de riesgo <b>{banda}</b>, lo que refleja un perfil "
            f"crediticio {'excelente' if banda in ('A+','A') else 'satisfactorio'}. "
            f"Con un ingreso neto mensual de <b>{ing_fmt}</b> y un porcentaje de descuento "
            f"de nómina de <b>{variables.get('porcentaje_descuento_nomina',0)*100:.1f}%</b>, "
            f"el solicitante cumple con todos los requisitos establecidos en la política crediticia vigente. "
            f"La tasa aplicable es de <b>{tasa_ea*100:.2f}% E.A.</b> ({tasa_concepto*100:.4f}% mensual).",
            s_body))
    elif banda == "C":
        story.append(Paragraph(
            f"El solicitante <b>{nombre}</b> obtuvo un score de <b>{score} puntos</b>, "
            f"ubicandose en la banda <b>{banda}</b>. Si bien el perfil no genera un rechazo "
            f"automatico, las condiciones crediticias presentan factores de riesgo que requieren "
            f"evaluación adicional. La solicitud queda en estado de <b>REVISION MANUAL</b> "
            f"y debera ser analizada por el comite de credito antes de emitir una decisión definitiva.",
            s_body))
    else:
        motivo = decision_obj.get("motivo_rechazo", "No cumple con los criterios minimos.")
        story.append(Paragraph(
            f"Luego de efectuado el analisis del perfil financiero del solicitante "
            f"<b>{nombre}</b>, el Motor de Scoring Crediticio ha determinado la "
            f"<b>NO APROBACION</b> de la solicitud de crédito. "
            f"El motivo de la decisión es el siguiente: <b>{motivo}</b>. "
            f"El solicitante podra presentar una nueva solicitud una vez subsanada "
            f"la condición que originó el rechazo.",
            s_body))

    # ── Condiciones aprobadas por politica ───────────
    if aprobado:
        tasa     = decision_obj.get("tasa_interes_mensual", 0)
        tasa_ea  = (1 + tasa) ** 12 - 1 if tasa else 0
        monto_ap = decision_obj.get("monto_aprobado", 0)
        plazo_ap = decision_obj.get("plazo_meses", 0)
        cuota_max= decision_obj.get("couta_mensual", 0)

        story.append(Paragraph("CONDICIONES MÁXIMAS APROBADAS POR POLÍTICA", s_sec))
        s_pol_lbl = ParagraphStyle("pol_lbl", parent=styles["Normal"],
            fontSize=9, fontName="Helvetica-Bold", textColor=colors.white,
            leading=12, alignment=TA_LEFT)
        s_pol_val = ParagraphStyle("pol_val", parent=styles["Normal"],
            fontSize=9, fontName="Helvetica", textColor=colors.HexColor("#1F2937"),
            leading=12, alignment=TA_LEFT)
        data_pol = [
            [Paragraph("Monto Máximo", s_pol_lbl),
             Paragraph(f"$ {monto_ap:,.0f}", s_pol_val),
             Paragraph("Plazo Máximo", s_pol_lbl),
             Paragraph(f"{plazo_ap} meses", s_pol_val)],
            [Paragraph("Cuota Máxima (30% ingreso neto)", s_pol_lbl),
             Paragraph(f"$ {cuota_max:,.0f}", s_pol_val),
             Paragraph("Tasa E.A.", s_pol_lbl),
             Paragraph(f"{tasa_ea*100:.2f}%  ({tasa*100:.4f}% mensual)", s_pol_val)],
        ]
        t_pol = Table(data_pol, colWidths=[5.5*cm, 4*cm, 3.5*cm, 5*cm])
        t_pol.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,-1), colors.HexColor("#E2EFDA")),
            ("BACKGROUND", (0,0), (0,-1), colors.HexColor("#1E6B32")),
            ("BACKGROUND", (2,0), (2,-1), colors.HexColor("#1E6B32")),
            ("TEXTCOLOR", (0,0), (0,-1), colors.white),
            ("TEXTCOLOR", (2,0), (2,-1), colors.white),
            ("FONTNAME", (0,0), (-1,-1), "Helvetica"),
            ("FONTNAME", (0,0), (0,-1), "Helvetica-Bold"),
            ("FONTNAME", (2,0), (2,-1), "Helvetica-Bold"),
            ("FONTSIZE", (0,0), (-1,-1), 9),
            ("GRID", (0,0), (-1,-1), 0.5, colors.HexColor("#BFBFBF")),
            ("PADDING", (0,0), (-1,-1), 5),
        ]))
        story.append(t_pol)

        # ── Analisis de la solicitud ─────────────────
        analisis = decision_obj.get("analisis_solicitud", {})
        escenarios = analisis.get("escenarios", [])
        problemas  = analisis.get("problemas", [])

        story.append(Paragraph("ANÁLISIS DE LA SOLICITUD", s_sec))

        if analisis.get("solicitud_dentro_politica"):
            story.append(Paragraph(
                "La solicitud del cliente se encuentra dentro de los parametros de politica aprobados.",
                s_body))
        else:
            for p in problemas:
                story.append(Paragraph(f"Atencion: {p}", s_nota))

        # Escenarios
        if escenarios:
            story.append(Spacer(1, 6))
            s_esc_h = ParagraphStyle("esc_h", parent=styles["Normal"],
                fontSize=8, fontName="Helvetica-Bold", textColor=colors.white,
                alignment=TA_CENTER, leading=10)
            s_esc_desc = ParagraphStyle("esc_d", parent=styles["Normal"],
                fontSize=8, fontName="Helvetica", textColor=colors.HexColor("#374151"),
                leading=11, alignment=TA_LEFT)
            s_esc_c = ParagraphStyle("esc_c", parent=styles["Normal"],
                fontSize=8, fontName="Helvetica", textColor=colors.HexColor("#374151"),
                alignment=TA_CENTER, leading=10)

            h_esc = [[
                Paragraph("Opción", s_esc_h),
                Paragraph("Descripción", s_esc_h),
                Paragraph("Monto", s_esc_h),
                Paragraph("Plazo", s_esc_h),
                Paragraph("Cuota Mensual", s_esc_h),
                Paragraph("Total a Pagar", s_esc_h),
                Paragraph("Capacidad", s_esc_h),
            ]]
            for e in escenarios:
                h_esc.append([
                    Paragraph(e.get("opcion",""), s_esc_c),
                    Paragraph(e.get("descripcion",""), s_esc_desc),
                    Paragraph(f"$ {e.get('monto',0):,.0f}", s_esc_c),
                    Paragraph(f"{e.get('plazo_meses',0)}m", s_esc_c),
                    Paragraph(f"$ {e.get('cuota_mensual',0):,.0f}", s_esc_c),
                    Paragraph(f"$ {e.get('total_pagar',0):,.0f}", s_esc_c),
                    Paragraph("SÍ" if e.get("cabe_en_capacidad") else "NO", s_esc_c),
                ])

            t_esc = Table(h_esc, colWidths=[1.1*cm, 5*cm, 2.8*cm, 1.2*cm, 2.6*cm, 2.8*cm, 1.5*cm])
            ts_esc = TableStyle([
                ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#1F3864")),
                ("GRID", (0,0), (-1,-1), 0.4, colors.HexColor("#BFBFBF")),
                ("LEFTPADDING",   (0,0), (-1,-1), 4),
                ("RIGHTPADDING",  (0,0), (-1,-1), 4),
                ("TOPPADDING",    (0,0), (-1,-1), 5),
                ("BOTTOMPADDING", (0,0), (-1,-1), 5),
                ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
                ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.white, colors.HexColor("#F7FBFF")]),
            ])
            # Color columna capacidad
            for i, e in enumerate(escenarios, start=1):
                color_cap = colors.HexColor("#E2EFDA") if e.get("cabe_en_capacidad") else colors.HexColor("#FCE4D6")
                ts_esc.add("BACKGROUND", (6,i), (6,i), color_cap)
            t_esc.setStyle(ts_esc)
            story.append(t_esc)

            # Notas de escenarios
            story.append(Spacer(1, 4))
            for e in escenarios:
                story.append(Paragraph(
                    f"Opcion {e.get('opcion')}: {e.get('nota','')}",
                    ParagraphStyle("nota_esc", parent=styles["Normal"],
                        fontSize=8, fontName="Helvetica-Oblique",
                        textColor=colors.HexColor("#595959"), spaceAfter=2)
                ))

        # ── Tabla de amortizacion (condiciones solicitadas) ──
        cond_sol = decision_obj.get("condiciones_solicitadas", {})
        if cond_sol:
            monto_s = cond_sol.get("monto", 0)
            plazo_s = cond_sol.get("plazo_meses", 0)
            tasa_s  = cond_sol.get("tasa_interes_mensual", 0)

            story.append(Paragraph("TABLA DE AMORTIZACIÓN — CONDICIONES SOLICITADAS", s_sec))
            story.append(Paragraph(
                f"Monto: $ {monto_s:,.0f}  |  Plazo: {plazo_s} meses  |  "
                f"Tasa mensual: {tasa_s*100:.4f}%  |  Sistema: Cuota Fija (Francés)",
                s_info))

            amort = calcular_amortizacion(monto_s, tasa_s * 12, plazo_s)
            header_a = [["Mes", "Cuota ($)", "Capital ($)", "Interés ($)", "Saldo ($)"]]
            rows_a = [[str(r["mes"]), f"{r['cuota']:,.0f}", f"{r['capital']:,.0f}",
                       f"{r['interes']:,.0f}", f"{r['saldo']:,.0f}"] for r in amort]
            total_c = sum(r["cuota"] for r in amort)
            total_k = sum(r["capital"] for r in amort)
            total_i = sum(r["interes"] for r in amort)
            rows_a.append(["TOTAL", f"{total_c:,.0f}", f"{total_k:,.0f}", f"{total_i:,.0f}", "-"])

            t_a = Table(header_a + rows_a, colWidths=[1.8*cm, 3.8*cm, 3.8*cm, 3.8*cm, 3.8*cm])
            ts_a = TableStyle([
                ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#1F3864")),
                ("TEXTCOLOR", (0,0), (-1,0), colors.white),
                ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
                ("FONTSIZE", (0,0), (-1,-1), 8),
                ("ALIGN", (0,0), (-1,-1), "CENTER"),
                ("GRID", (0,0), (-1,-1), 0.4, colors.HexColor("#BFBFBF")),
                ("PADDING", (0,0), (-1,-1), 4),
                ("BACKGROUND", (0,-1), (-1,-1), colors.HexColor("#D6E4F0")),
                ("FONTNAME", (0,-1), (-1,-1), "Helvetica-Bold"),
            ])
            for i in range(1, len(rows_a)):
                bg = colors.HexColor("#F7FBFF") if i % 2 == 0 else colors.white
                ts_a.add("BACKGROUND", (0,i), (-1,i), bg)
            t_a.setStyle(ts_a)
            story.append(t_a)

    else:
        # Rechazado
        story.append(Paragraph("CONCEPTO DE LA DECISIÓN", s_sec))
        doc_num = cliente['numero_documento']
        if banda == "C":
            story.append(Paragraph(
                f"El solicitante con documento N {doc_num} obtuvo un score de {score} puntos, "
                f"ubicandose en la banda {banda}. La solicitud requiere REVISION MANUAL "
                f"por parte del comite de credito antes de emitir una decisión definitiva.", s_body))
        else:
            motivo = decision_obj.get("motivo_rechazo", "No cumple con los criterios minimos.")
            story.append(Paragraph(
                f"El solicitante con documento N {doc_num} no cumple con los requisitos. "
                f"Motivo: {motivo}. Podra presentar una nueva solicitud una vez subsanada "
                f"la condición que originó el rechazo.", s_body))

    # ── Pie ──────────────────────────────────────────
    story.append(Spacer(1, 20))
    story.append(HRFlowable(width="100%", thickness=1,
        color=colors.HexColor("#BFBFBF"), spaceAfter=8))
    story.append(Paragraph(
        "Documento generado automáticamente por el Motor de Scoring Crediticio. "
        "Esta carta tiene validez informativa y no constituye un contrato de credito.", s_pie))

    doc.build(story)
    return True


# =====================================================
# MAIN
# =====================================================
def main():
    if len(sys.argv) < 2:
        print("Uso: python procesar_clientes.py herramienta_credito.xlsx")
        sys.exit(1)

    ruta_excel = sys.argv[1]
    if not os.path.exists(ruta_excel):
        print(f"❌ Archivo no encontrado: {ruta_excel}")
        sys.exit(1)

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    print(f"\n{'='*55}")
    print("  MOTOR DE SCORING CREDITICIO")
    print(f"{'='*55}\n")

    cliente, wb = leer_formulario(ruta_excel)
    doc = cliente["numero_documento"]
    print(f"  Cliente:  {doc}")
    print(f"  Pagador:  {cliente.get('nom_pagador','')}")
    print(f"  Monto:    $ {float(cliente.get('monto_solicitado',0)):,.0f}")
    print(f"  Plazo:    {cliente.get('plazo_meses_solicitado',0)} meses\n")

    # Llamar a la API
    payload = construir_payload(cliente)
    try:
        print("  Consultando API...")
        resp = requests.post(API_URL, json=payload, timeout=15)
        resp.raise_for_status()
        resultado = resp.json()
    except requests.exceptions.ConnectionError:
        print("  ❌ No se pudo conectar a la API.")
        print("     Asegúrese de que esté corriendo: uvicorn app.main:app --reload\n")
        sys.exit(1)
    except Exception as e:
        print(f"  ❌ Error en la API: {e}\n")
        sys.exit(1)

    # Resultado
    decision_obj = resultado.get("decision", {})
    banda        = resultado.get("score_final", {}).get("banda_riesgo", "N/A")
    score        = resultado.get("score_base", {}).get("score_base", 0)
    aprobado     = decision_obj.get("aprobado", False)
    decision_txt = "APROBADO" if aprobado else ("REVISIÓN" if banda == "C" else "RECHAZADO")

    print(f"  Score:    {score} / 1000")
    print(f"  Banda:    {banda}")
    print(f"  Decisión: {decision_txt}")
    if aprobado:
        print(f"  Monto ap: $ {decision_obj.get('monto_aprobado',0):,.0f}")
        print(f"  Cuota:    $ {decision_obj.get('couta_mensual',0):,.0f}")

    # Generar PDF
    ruta_pdf = os.path.join(OUTPUT_DIR, f"evaluacion_{doc}.pdf")
    print(f"\n  Generando PDF...")
    pdf_ok = generar_pdf(cliente, resultado, ruta_pdf)
    print(f"  ✅ PDF: {ruta_pdf}")

    # Guardar en historial
    print(f"  Guardando en historial...")
    guardar_historial(wb, cliente, resultado, pdf_ok)
    wb.save(ruta_excel)
    print(f"  ✅ Historial actualizado en: {ruta_excel}")

    print(f"\n{'='*55}")
    print(f"  ✅ Proceso completado exitosamente")
    print(f"{'='*55}\n")


if __name__ == "__main__":
    main()