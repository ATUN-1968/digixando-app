import io
from datetime import datetime
from fpdf import FPDF

def limpiar_txt(texto) -> str:
    if texto is None:
        return ""
    s = str(texto)
    reemplazos = {
        "€": "EUR", "–": "-", "—": "-", "“": '"', "”": '"', "’": "'"
    }
    for k, v in reemplazos.items():
        s = s.replace(k, v)
    return s.encode("latin-1", "ignore").decode("latin-1")

class PDFInformeGestoria(FPDF):
    def __init__(self, despacho: str, trimestre: str, id_lote: str = ""):
        super().__init__(orientation="P", unit="mm", format="A4")
        self.despacho = limpiar_txt(despacho)
        self.trimestre = limpiar_txt(trimestre)
        self.id_lote = limpiar_txt(id_lote)
        self.set_auto_page_break(auto=True, margin=18)

    def header(self):
        self.set_fill_color(15, 23, 42)
        self.rect(10, 8, 190, 22, "F")
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 11)
        self.set_xy(14, 12)
        self.cell(120, 6, "DIGIXANDO.ES | REVISIÓN DOCUMENTAL Y CLASIFICACIÓN CONTABLE", ln=0)
        self.set_font("Helvetica", "B", 9)
        self.set_xy(134, 12)
        self.cell(62, 6, f"PERIODO: {self.trimestre}", align="R", ln=1)

        self.set_font("Helvetica", "", 8.5)
        self.set_text_color(203, 213, 225)
        self.set_xy(14, 19)
        self.cell(120, 5, "Control Previo de Requisitos Formales IVA / IRPF / IS (LIVA y RD 1619/2012)", ln=0)
        self.set_xy(134, 19)
        info_der = f"ID: {self.id_lote}" if self.id_lote else self.despacho[:35]
        self.cell(62, 5, info_der, align="R", ln=1)
        self.ln(10)

    def footer(self):
        self.set_y(-13)
        self.set_draw_color(203, 213, 225)
        self.line(10, self.get_y(), 200, self.get_y())
        self.set_font("Helvetica", "I", 7.5)
        self.set_text_color(100, 116, 139)
        fecha_hoy = datetime.now().strftime("%d/%m/%Y")
        self.cell(130, 6, f"Despacho: {self.despacho[:35]} | Filtro preventivo LIVA y Art. 105 LGT.", align="L")
        self.cell(60, 6, f"Pag. {self.page_no()} | {fecha_hoy}", align="R")
def crear_pdf_revision_gestoria(meta: dict, registros: list[dict]) -> bytes:
    pdf = PDFInformeGestoria(
        meta.get("despacho", "Asesoria"),
        meta.get("trimestre", ""),
        meta.get("id_lote", "")
    )
    pdf.add_page()

    cliente = limpiar_txt(meta.get("cliente", ""))
    nif = limpiar_txt(meta.get("nif", ""))
    id_lote = limpiar_txt(meta.get("id_lote", ""))
    fecha_proc = limpiar_txt(meta.get("fecha_procesado", datetime.now().strftime("%d/%m/%Y")))

    pdf.set_text_color(15, 23, 42)
    pdf.set_font("Helvetica", "B", 12)
    pdf.cell(0, 7, "INFORME DE REVISIÓN DOCUMENTAL Y CLASIFICACIÓN CONTABLE", ln=1)
    pdf.set_font("Helvetica", "", 9)
    pdf.set_text_color(71, 85, 105)
    subtitulo = f"Titular: {cliente} (NIF: {nif})"
    if id_lote:
        subtitulo += f"  |  ID: {id_lote}  |  Procesado: {fecha_proc}"
    pdf.cell(0, 5, subtitulo, ln=1)
    pdf.ln(4)

    deducibles = [r for r in registros if r["estado_fiscal"] == "DEDUCIBLE"]
    incidencias = [r for r in registros if r["estado_fiscal"] != "DEDUCIBLE"]

    tot_base_ok = sum(r["base_imponible"] for r in deducibles)
    tot_iva_ok = sum(r["cuota_iva"] for r in deducibles)
    tot_inc_importe = sum(r["total"] for r in incidencias)
    tot_inc_iva = sum(r["cuota_iva"] for r in incidencias)

    y_kpi = pdf.get_y()
    cajas = [
        ("DOCUMENTOS PROCESADOS", f"{len(registros)} docs ({len(deducibles)} OK)", (37, 99, 235)),
        ("BASE + IVA LISTO IMPORTAR", f"{tot_base_ok:,.2f} EUR + {tot_iva_ok:,.2f} EUR", (22, 163, 74)),
        ("TOTAL EXCLUIDO / REVISIÓN", f"{tot_inc_importe:,.2f} EUR ({len(incidencias)} docs)", (185, 28, 28)),
    ]
    for i, (titulo, valor, color) in enumerate(cajas):
        x = 10 + i * 64.5
        pdf.set_fill_color(248, 250, 252)
        pdf.set_draw_color(203, 213, 225)
        pdf.rect(x, y_kpi, 61, 16, "FD")
        pdf.set_xy(x + 3, y_kpi + 2.5)
        pdf.set_font("Helvetica", "B", 7.5)
        pdf.set_text_color(100, 116, 139)
        pdf.cell(55, 4, titulo, ln=1)
        pdf.set_xy(x + 3, y_kpi + 7.5)
        pdf.set_font("Helvetica", "B", 9.5)
        pdf.set_text_color(*color)
        pdf.cell(55, 5, valor, ln=1)

    pdf.set_y(y_kpi + 21)

    pdf.set_text_color(15, 23, 42)
    pdf.set_font("Helvetica", "B", 10)
    pdf.cell(0, 6, "1. RELACIÓN DE DOCUMENTOS CON INCIDENCIA FORMAL (EXCLUIDOS O EN REVISIÓN)", ln=1)
    pdf.ln(1)

    anchos = [8, 16, 18, 38, 20, 18, 72]
    headers = ["N°", "ID_DOC", "FECHA", "PROVEEDOR / EMISOR", "TOTAL", "IVA", "MOTIVO DE EXCLUSIÓN / REVISIÓN"]

    def pintar_cabecera_tabla():
        pdf.set_fill_color(153, 27, 27)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", "B", 7.2)
        for w, h in zip(anchos, headers):
            align = "C" if h in ("N°", "ID_DOC", "FECHA", "TOTAL", "IVA") else "L"
            pdf.cell(w, 6.5, limpiar_txt(h), border=1, align=align, fill=True)
        pdf.ln()

    pintar_cabecera_tabla()

    pdf.set_font("Helvetica", "", 7.2)
    for idx, r in enumerate(incidencias, start=1):
        motivo_txt = limpiar_txt(r["motivo_alerta"])
        prov_txt = limpiar_txt(r["proveedor"])[:22]

        # Calcular altura dinamica segun lineas del motivo
        lineas_est = max(1, (len(motivo_txt) // 46) + (1 if len(motivo_txt) % 46 > 0 else 0))
        alto_fila = max(6.0, lineas_est * 4.2 + 1.5)

        if pdf.get_y() + alto_fila > 265:
            pdf.add_page()
            pintar_cabecera_tabla()
            pdf.set_font("Helvetica", "", 7.2)

        if r["estado_fiscal"] == "NO_DEDUCIBLE":
            pdf.set_fill_color(254, 242, 242)
        else:
            pdf.set_fill_color(254, 252, 232)

        pdf.set_text_color(30, 41, 59)
        x_ini = pdf.get_x()
        y_ini = pdf.get_y()

        celdas_fijas = [
            (anchos[0], str(idx), "C"),
            (anchos[1], limpiar_txt(r["id_doc"]), "C"),
            (anchos[2], limpiar_txt(r["fecha"]), "C"),
            (anchos[3], prov_txt, "L"),
            (anchos[4], f"{r['total']:,.2f} EUR", "R"),
            (anchos[5], f"{r['cuota_iva']:,.2f} EUR", "R"),
        ]
        cur_x = x_ini
        for w, val, al in celdas_fijas:
            pdf.set_xy(cur_x, y_ini)
            pdf.cell(w, alto_fila, val, border=1, align=al, fill=True)
            cur_x += w

        # Celda final con salto de linea automatico
        pdf.set_xy(cur_x, y_ini)
        pdf.rect(cur_x, y_ini, anchos[6], alto_fila, "FD")
        pdf.set_xy(cur_x + 1, y_ini + 0.8)
        pdf.multi_cell(anchos[6] - 2, 4.0, motivo_txt, border=0, align="L")

        pdf.set_y(y_ini + alto_fila)

    pdf.set_fill_color(226, 232, 240)
    pdf.set_text_color(15, 23, 42)
    pdf.set_font("Helvetica", "B", 7.8)
    pdf.cell(anchos[0] + anchos[1] + anchos[2] + anchos[3], 7, f"TOTAL ({len(incidencias)} DOCUMENTOS)", border=1, align="R", fill=True)
    pdf.cell(anchos[4], 7, f"{tot_inc_importe:,.2f} EUR", border=1, align="R", fill=True)
    pdf.cell(anchos[5], 7, f"{tot_inc_iva:,.2f} EUR", border=1, align="R", fill=True)
    pdf.cell(anchos[6], 7, f"IVA no deducible: {tot_inc_iva:,.2f} EUR", border=1, align="L", fill=True)
    pdf.ln(10)

    if pdf.get_y() > 240:
        pdf.add_page()
    y_conf = pdf.get_y()
    pdf.set_fill_color(248, 250, 252)
    pdf.set_draw_color(148, 163, 184)
    pdf.rect(10, y_conf, 190, 26, "FD")
    pdf.set_xy(13, y_conf + 2.5)
    pdf.set_font("Helvetica", "B", 8.5)
    pdf.set_text_color(15, 23, 42)
    pdf.cell(0, 5, "CONFORMIDAD DEL TITULAR (ACREDITACIÓN DEL GASTO - ART. 105 LGT)", ln=1)
    pdf.set_xy(13, y_conf + 7.5)
    pdf.set_font("Helvetica", "", 7.8)
    pdf.set_text_color(51, 65, 85)
    texto_legal = (
        f"El titular {cliente} queda informado de que los {len(incidencias)} documentos detallados "
        f"(Total: {tot_inc_importe:,.2f} EUR | IVA: {tot_inc_iva:,.2f} EUR) no se incluyen en la deducción "
        f"de IVA por incumplir requisitos formales (Art. 97 LIVA) o requerir acreditación de afectación (Art. 95 LIVA)."
    )
    pdf.multi_cell(184, 4, limpiar_txt(texto_legal))
    pdf.set_xy(13, y_conf + 20)
    pdf.set_font("Helvetica", "B", 7.8)
    pdf.cell(90, 5, "Sello Despacho / Asesoria:", align="L")
    pdf.cell(90, 5, "Firma Conforme Titular:", align="L")

    return bytes(pdf.output())
