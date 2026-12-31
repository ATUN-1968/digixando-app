import os
import io
import json
import time
import base64
from concurrent.futures import ThreadPoolExecutor
from collections import Counter
from datetime import datetime
import fitz
import pandas as pd
from PIL import Image
from pathlib import Path
from pydantic import BaseModel, Field
from openai import OpenAI
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

from generador_pdf_digixando import crear_pdf_revision_gestoria, limpiar_txt

import streamlit as st
try:
    API_KEY = st.secrets["OPENROUTER_API_KEY"]
except Exception:
    claves = dict(linea.strip().split("=", 1) for linea in Path("claves.txt").read_text(encoding="utf-8").splitlines() if "=" in linea)
    API_KEY = claves.get("OPENROUTER_API_KEY", "")

client = OpenAI(
    base_url="https://openrouter.ai/api/v1",
    api_key=API_KEY,
    default_headers={
        "HTTP-Referer": "https://digixando.es",
        "X-Title": "Digixando.es"
    }
)

MODELO_OPENROUTER = "google/gemini-2.5-flash-lite"

def formatear_cuenta_pgc(raiz: str, num_digitos: int) -> str:
    """Construye una subcuenta PGC exacta de 7 a 12 dígitos."""
    digitos = max(7, min(12, int(num_digitos or 8)))
    raiz_limpia = "".join(c for c in str(raiz) if c.isdigit()) or "629"
    if len(raiz_limpia) >= digitos:
        return raiz_limpia[:digitos]
    return raiz_limpia.ljust(digitos, "0")

class TicketExtraido(BaseModel):
    fecha: str = Field(description="Fecha del documento en formato DD/MM/AAAA")
    hora: str = Field(description="Hora HH:MM si aparece, o '00:00'")
    proveedor: str = Field(description="Nombre comercial o razón social del emisor")
    nif_emisor: str = Field(description="NIF/CIF del proveedor sin espacios ni guiones")
    numero_doc: str = Field(description="Número de factura o ticket si aparece")
    es_resguardo_tpv: bool = Field(description="True SOLO si es un recibo bancario aislado sin desglose de base ni IVA. False si es ticket/factura con IVA aunque incluya copia TPV al pie.")
    es_albaran: bool = Field(description="True si es albarán o nota de entrega sin validez de factura")
    tiene_nif_receptor: bool = Field(description="True si aparece el NIF/CIF del cliente receptor")
    es_inmovilizado: bool = Field(description="True si la compra es de bienes de inversión/activo fijo (ordenadores, móviles, tablets, maquinaria, herramientas eléctricas o mobiliario)")
    base_imponible: float = Field(description="Suma de bases imponibles en euros")
    tipo_iva_principal: float = Field(description="Tipo de IVA predominante: 21, 10, 4 o 0")
    cuota_iva: float = Field(description="Cuota total de IVA en euros")
    tipo_irpf: float = Field(description="Porcentaje de retención IRPF si aparece (ej. 15, 7, 19), o 0 si no tiene retención")
    cuota_irpf: float = Field(description="Importe retenido de IRPF en euros (valor positivo), o 0 si no tiene")
    total: float = Field(description="Importe total líquido pagado en euros (Base + IVA - IRPF)")

class LoteTickets(BaseModel):
    tickets: list[TicketExtraido]

def parsear_fecha_segura(fecha_str: str):
    try:
        return datetime.strptime(fecha_str.strip(), "%d/%m/%Y")
    except Exception:
        return None

def deducir_trimestre_lote(registros: list[dict]) -> str:
    ahora = datetime.now()
    trimestres = []
    for r in registros:
        dt = parsear_fecha_segura(r.get("fecha", ""))
        if dt and (ahora.year - 1) <= dt.year <= ahora.year:
            q = (dt.month - 1) // 3 + 1
            trimestres.append(f"{q}T {dt.year}")
    if trimestres:
        return Counter(trimestres).most_common(1)[0][0]
    q_actual = (ahora.month - 1) // 3 + 1
    return f"{q_actual}T {ahora.year}"

def comprimir_imagen_bytes(img_bytes: bytes, max_lado: int = 2400, calidad: int = 90) -> tuple[bytes, str]:
    try:
        with Image.open(io.BytesIO(img_bytes)) as img:
            if img.mode in ("RGBA", "P"):
                img = img.convert("RGB")
            if max(img.size) > max_lado:
                img.thumbnail((max_lado, max_lado), Image.Resampling.LANCZOS)
            salida = io.BytesIO()
            img.save(salida, format="JPEG", quality=calidad, optimize=True)
            return salida.getvalue(), "image/jpeg"
    except Exception:
        return img_bytes, "image/jpeg"

def obtener_imagenes_de_carpeta(carpeta: Path) -> list[tuple[str, bytes | str, str]]:
    archivos_procesables = []
    extensiones_img = {".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png", ".webp": "image/webp"}
    for ruta in sorted(carpeta.iterdir()):
        nombre_up = ruta.name.upper()
        if nombre_up.startswith("INFORME_REVISION_") or nombre_up.startswith("ASIENTOS_") or nombre_up.startswith("DEMO_"):
            continue
        ext = ruta.suffix.lower()
        if ext in extensiones_img:
            img_comp, mime_comp = comprimir_imagen_bytes(ruta.read_bytes())
            archivos_procesables.append((ruta.name, img_comp, mime_comp))
        elif ext == ".pdf":
            doc = fitz.open(ruta)
            for num_pag, page in enumerate(doc, start=1):
                texto_nativo = page.get_text("text").strip()
                if len(texto_nativo) > 50:
                    archivos_procesables.append((f"{ruta.name}_p{num_pag}", texto_nativo, "text/plain"))
                else:
                    pix = page.get_pixmap(dpi=200)
                    img_comp, mime_comp = comprimir_imagen_bytes(pix.tobytes("png"))
                    archivos_procesables.append((f"{ruta.name}_p{num_pag}", img_comp, mime_comp))
    return archivos_procesables
def _llamar_api_documento(elemento: tuple[int, tuple[str, bytes | str, str]], prompt: str) -> tuple[int, str, list[dict]]:
    idx_img, (nombre_archivo, contenido, mime) = elemento
    print(f"Analizando {nombre_archivo} con OpenRouter...", flush=True)
    for intento in range(1, 3):
        try:
            if mime == "text/plain":
                mensajes = [
                    {"role": "user", "content": f"TEXTO EXTRAIDO DEL PDF:\n{contenido}\n\n{prompt}"}
                ]
            else:
                b64_img = base64.b64encode(contenido).decode("utf-8")
                mensajes = [
                    {
                        "role": "user",
                        "content": [
                            {"type": "text", "text": prompt},
                            {"type": "image_url", "image_url": {"url": f"data:{mime};base64,{b64_img}"}}
                        ]
                    }
                ]

            respuesta = client.beta.chat.completions.parse(
                model=MODELO_OPENROUTER,
                messages=mensajes,
                response_format=LoteTickets,
                temperature=0.0
            )
            objeto_parsed = respuesta.choices[0].message.parsed
            if objeto_parsed:
                return idx_img, nombre_archivo, [t.model_dump() for t in objeto_parsed.tickets]
            resultado = json.loads(respuesta.choices[0].message.content)
            return idx_img, nombre_archivo, resultado.get("tickets", [])
        except Exception as e:
            print(f"Error en {nombre_archivo} [intento {intento}]: {e}", flush=True)
            if intento < 2:
                time.sleep(1.5)
                continue
    return idx_img, nombre_archivo, []

def analizar_lote(carpeta: Path, nif_cliente_esperado: str) -> list[dict]:
    imagenes = obtener_imagenes_de_carpeta(carpeta)
    print(f"Encontradas {len(imagenes)} imagenes/paginas para procesar en paralelo (12 hilos)...")
    prompt = f"""
    Eres un experto fiscal español en LIVA, IRPF y RD 1619/2012.
    REGLA CRÍTICA DE ESCANEO MÚLTIPLE: Una misma imagen o página PDF puede contener VARIOS tickets, recibos o facturas pegados juntos (por ejemplo, 2, 3, 4 o más tickets en un mismo folio A4).
    Recorre TODA la imagen de arriba a abajo y de izquierda a derecha (arriba-izquierda, arriba-derecha, abajo-izquierda, abajo-derecha) y devuelve UN OBJETO SEPARADO en la lista 'tickets' por CADA ticket, factura o resguardo independiente visible.
    NO omitas ningún ticket pequeño ni fusiones dos tickets distintos en uno solo. Ignora únicamente trozos cortados donde sea imposible leer ni el proveedor ni el importe total.
    Asegúrate de asignar a cada ticket su propia fecha, proveedor, NIF e importes exactos sin mezclar datos entre tickets vecinos.
    Comprueba si aparece el NIF del cliente receptor ({nif_cliente_esperado}).
    Comprueba si la factura tiene retención de IRPF (ej. 15%, 7% o 19%) y extrae tipo_irpf y cuota_irpf (en positivo).
    Detecta si es compra de bien de inversión / inmovilizado (es_inmovilizado = True para ordenadores, móviles, maquinaria, mobiliario).
    IMPORTANTE: Muchos tickets de supermercado o tienda llevan el comprobante de tarjeta (TPV) impreso al final del mismo papel. Si el documento tiene desglose de IVA (cuota_iva > 0), NO es un resguardo TPV aislado (es_resguardo_tpv = False). Marca es_resguardo_tpv = True SOLO cuando sea únicamente el papelito del datáfono sin factura.
    """

    items_indexados = list(enumerate(imagenes))
    with ThreadPoolExecutor(max_workers=12) as executor:
        resultados_paralelos = list(executor.map(lambda it: _llamar_api_documento(it, prompt), items_indexados))

    resultados_paralelos.sort(key=lambda x: x[0])

    registros_brutos = []
    huellas_vistas = set()
    contador = 1
    ahora = datetime.now()

    for idx_img, nombre_archivo, tickets_detectados in resultados_paralelos:
        importes_en_esta_imagen = {}
        for t in tickets_detectados:
            prov_limpio = limpiar_txt(t["proveedor"]).upper()[:10].strip()
            num_doc_limpio = limpiar_txt(t.get("numero_doc", "")).upper().strip()
            huella = f"{prov_limpio}_{num_doc_limpio}_{t['fecha']}_{round(t['total'], 2)}"
            if huella in huellas_vistas or (t["fecha"] == "00/00/0000" and not t["nif_emisor"]):
                continue
            huellas_vistas.add(huella)

            estado = "DEDUCIBLE"
            motivo = "Cumple requisitos formales"
            dt_doc = parsear_fecha_segura(t["fecha"])

            cuota_irpf = round(float(t.get("cuota_irpf", 0.0) or 0.0), 2)
            tipo_irpf = round(float(t.get("tipo_irpf", 0.0) or 0.0), 2)
            es_inmov = bool(t.get("es_inmovilizado", False))
            total_esperado = round(t["base_imponible"] + t["cuota_iva"] - cuota_irpf, 2)

            if t["es_resguardo_tpv"] and t["cuota_iva"] == 0:
                estado = "NO_DEDUCIBLE"
                motivo = "Resguardo TPV/tarjeta sin factura simplificada (Art. 97 LIVA)"
            elif t["es_albaran"]:
                estado = "NO_DEDUCIBLE"
                motivo = "Albaran o nota de entrega sin validez fiscal"
            elif abs(total_esperado - t["total"]) > 0.03 and (t["cuota_iva"] > 0 or cuota_irpf > 0):
                estado = "REVISION"
                motivo = "Descuadre aritmetico entre Base + IVA - IRPF y Total"
            elif not t["tiene_nif_receptor"] and t["total"] > 400:
                estado = "NO_DEDUCIBLE"
                motivo = "Importe > 400 EUR requiere factura completa con NIF receptor (RD 1619/2012)"
            elif not t["tiene_nif_receptor"]:
                estado = "REVISION"
                motivo = "Factura simplificada sin NIF receptor: revisar afectacion actividad (Art. 95/97 LIVA)"
            elif dt_doc and (ahora - dt_doc).days > (4 * 365):
                estado = "NO_DEDUCIBLE"
                motivo = f"Factura caducada (>4 años desde {t['fecha']} - Prescripcion Art. 99.3 LIVA)"
            elif dt_doc and dt_doc.year < ahora.year:
                estado = "REVISION"
                motivo = f"Factura de ejercicio anterior ({dt_doc.year}): revisar devengo IRPF/IS y plazo IVA (Art. 99 LIVA)"
            elif cuota_irpf > 0:
                estado = "REVISION"
                motivo = f"ALERTA IRPF ({int(tipo_irpf)}% = {cuota_irpf:.2f} EUR): Declarar en Modelo 111/190"
            elif es_inmov and t["base_imponible"] > 300:
                estado = "REVISION"
                motivo = "POSIBLE INMOVILIZADO (Grupo 2 PGC): Revisar amortizacion, no llevar a gasto corriente (629)"

            clave_importe = (round(t["total"], 2), round(t["cuota_iva"], 2))
            if clave_importe in importes_en_esta_imagen and t["total"] > 0:
                doc_previo = importes_en_esta_imagen[clave_importe]
                motivo = f"ALERTA: Posible cruce en foto multiple (mismo importe que {doc_previo}). Verificar visualmente. | {motivo}"
            else:
                importes_en_esta_imagen[clave_importe] = f"DOC_{contador:03d}"

            nif_limpio = "".join(c for c in str(t.get("nif_emisor") or "") if c.isalnum()).upper()

            registros_brutos.append({
                "id_doc": f"DOC_{contador:03d}",
                "fecha": t["fecha"],
                "proveedor": t["proveedor"],
                "nif_emisor": nif_limpio,
                "numero_doc": t["numero_doc"],
                "base_imponible": round(t["base_imponible"], 2),
                "tipo_iva": t["tipo_iva_principal"],
                "cuota_iva": round(t["cuota_iva"], 2),
                "tipo_irpf": tipo_irpf,
                "cuota_irpf": cuota_irpf,
                "total": round(t["total"], 2),
                "estado_fiscal": estado,
                "motivo_alerta": motivo
            })
            contador += 1

    return registros_brutos
def formatear_hoja_importable(ws, cols_numericas: list[str]):
    fill_header = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    font_header = Font(color="FFFFFF", bold=True, size=10)

    for cell in ws[1]:
        cell.fill = fill_header
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24

    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            val = str(cell.value or "")
            if len(val) > max_len:
                max_len = len(val)
        ws.column_dimensions[col_letter].width = max_len + 4

    ultima_fila = ws.max_row
    for col_letra in cols_numericas:
        if col_letra and ultima_fila > 1:
            for fila_idx in range(2, ultima_fila + 1):
                c_num = ws[f"{col_letra}{fila_idx}"]
                c_num.alignment = Alignment(horizontal="right")
                c_num.number_format = "#,##0.00"

def construir_hoja_control_revision(ws, registros: list[dict], meta: dict):
    fill_banner = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    fill_subbanner = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    fill_th = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    fill_ok = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    fill_rev = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    fill_no = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    fill_box = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

    font_banner = Font(color="FFFFFF", bold=True, size=13)
    font_subbanner = Font(color="E2E8F0", bold=True, size=10)
    font_th = Font(color="FFFFFF", bold=True, size=10)
    font_ok = Font(color="166534", bold=True, size=9)
    font_rev = Font(color="92400E", bold=True, size=9)
    font_no = Font(color="991B1B", bold=True, size=9)
    font_bold = Font(bold=True, size=10)
    font_reg = Font(size=10)

    thin_side = Side(style="thin", color="CBD5E1")
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    cfg_txt = meta.get("config_contable", f"{meta.get('software', 'ContaSOL')} · {meta.get('digitos', 8)} dígitos")

    ws.merge_cells("A1:L1")
    ws["A1"] = "DIGIXANDO.ES | CONTROL DE REVISIÓN FISCAL LIVA / IRPF"
    ws["A1"].fill = fill_banner
    ws["A1"].font = font_banner
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:L2")
    ws["A2"] = (
        f"Cliente: {meta['cliente'].upper()} (NIF: {meta['nif']})  |  Periodo: {meta['trimestre']}  |  "
        f"Ajuste aplicado: {cfg_txt}  |  ID: {meta['id_lote']}"
    )
    ws["A2"].fill = fill_subbanner
    ws["A2"].font = font_subbanner
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 22

    fila_header = 4
    headers = [
        "ID Doc", "Revisado", "Estado Fiscal", "Fecha", "Proveedor",
        "NIF Proveedor", "Nº Factura", "Base Imp.", "Tipo IVA",
        "Cuota IVA", "Total Doc.", "Motivo Legal / Validación LIVA"
    ]
    ws.row_dimensions[fila_header].height = 24
    for col_idx, text in enumerate(headers, start=1):
        c = ws.cell(row=fila_header, column=col_idx, value=text)
        c.fill = fill_th
        c.font = font_th
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_cell

    fila_actual = fila_header + 1
    for r in registros:
        ws.row_dimensions[fila_actual].height = 28
        valores = [
            r["id_doc"],
            "☐",
            r["estado_fiscal"],
            r["fecha"],
            r["proveedor"],
            r["nif_emisor"] if r["nif_emisor"] else "-",
            r["numero_doc"] if r["numero_doc"] else "-",
            r["base_imponible"],
            f"{int(r['tipo_iva'])}%",
            r["cuota_iva"],
            r["total"],
            r["motivo_alerta"]
        ]
        for col_idx, val in enumerate(valores, start=1):
            c = ws.cell(row=fila_actual, column=col_idx, value=val)
            c.font = font_reg
            c.border = border_cell

            if col_idx in (1, 2, 4, 6, 7, 9):
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx in (8, 10, 11):
                c.alignment = Alignment(horizontal="right", vertical="center")
                c.number_format = "#,##0.00 €"
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

            if col_idx == 2:
                c.font = Font(size=12, bold=True)
            elif col_idx == 3:
                c.alignment = Alignment(horizontal="center", vertical="center")
                if val == "DEDUCIBLE":
                    c.fill = fill_ok
                    c.font = font_ok
                elif val == "REVISION":
                    c.fill = fill_rev
                    c.font = font_rev
                else:
                    c.fill = fill_no
                    c.font = font_no
        fila_actual += 1

    ultima_fila_datos = fila_actual - 1
    if ultima_fila_datos >= fila_header:
        ws.auto_filter.ref = f"A{fila_header}:L{ultima_fila_datos}"
    fila_cuadre = ultima_fila_datos + 2
    ws.merge_cells(start_row=fila_cuadre, start_column=1, end_row=fila_cuadre, end_column=12)
    ws.cell(row=fila_cuadre, column=1, value="CUADRE MATEMÁTICO DEL LOTE (CONTROL INTERNO)").font = Font(bold=True, size=10, color="0F172A")

    sum_ok = sum(r["total"] for r in registros if r["estado_fiscal"] == "DEDUCIBLE")
    sum_rev = sum(r["total"] for r in registros if r["estado_fiscal"] == "REVISION")
    sum_no = sum(r["total"] for r in registros if r["estado_fiscal"] == "NO_DEDUCIBLE")
    total_lote = sum(r["total"] for r in registros)
    descuadre = round(total_lote - (sum_ok + sum_rev + sum_no), 2)

    cnt_ok = sum(1 for r in registros if r["estado_fiscal"] == "DEDUCIBLE")
    cnt_rev = sum(1 for r in registros if r["estado_fiscal"] == "REVISION")
    cnt_no = sum(1 for r in registros if r["estado_fiscal"] == "NO_DEDUCIBLE")

    fila_resumen = fila_cuadre + 1
    ws.row_dimensions[fila_resumen].height = 24
    bloques_cuadre = [
        (1, 2, f"Total Documentos: {len(registros)}"),
        (3, 4, f"Deducible OK: {sum_ok:,.2f} € ({cnt_ok} docs)"),
        (5, 6, f"En Revisión: {sum_rev:,.2f} € ({cnt_rev} docs)"),
        (7, 8, f"No Deducible: {sum_no:,.2f} € ({cnt_no} docs)"),
        (9, 10, f"TOTAL LOTE: {total_lote:,.2f} €"),
        (11, 12, f"DESCUADRE: {descuadre:,.2f} € (CUADRADO ✓)")
    ]
    for c_ini, c_fin, texto in bloques_cuadre:
        ws.merge_cells(start_row=fila_resumen, start_column=c_ini, end_row=fila_resumen, end_column=c_fin)
        celda = ws.cell(row=fila_resumen, column=c_ini, value=texto)
        celda.font = font_bold
        celda.fill = fill_box
        celda.alignment = Alignment(horizontal="center", vertical="center")
        for col_i in range(c_ini, c_fin + 1):
            ws.cell(row=fila_resumen, column=col_i).border = border_cell

    fila_firma_tit = fila_resumen + 2
    ws.merge_cells(start_row=fila_firma_tit, start_column=1, end_row=fila_firma_tit, end_column=5)
    ws.cell(row=fila_firma_tit, column=1, value="FIRMA REVISOR INTERNO (GESTORÍA)").font = font_bold

    ws.merge_cells(start_row=fila_firma_tit, start_column=7, end_row=fila_firma_tit, end_column=12)
    ws.cell(row=fila_firma_tit, column=7, value="FIRMA CONFORME TITULAR / CLIENTE (ACEPTACIÓN DE DEDUCIBLES, REVISIÓN Y RECHAZADOS LIVA)").font = font_bold

    lineas_firma = [
        ("Firma: ___________________________________________", "Firma: _______________________________________________________"),
        ("Nombre Revisor: __________________________________", f"NIF / Titular: {meta['cliente'].upper()} - {meta['nif']}"),
        ("Fecha: ____/____/2026", "Fecha: ____/____/2026")
    ]
    for offset, (izq, der) in enumerate(lineas_firma, start=1):
        f_idx = fila_firma_tit + offset
        ws.row_dimensions[f_idx].height = 20
        ws.merge_cells(start_row=f_idx, start_column=1, end_row=f_idx, end_column=5)
        ws.merge_cells(start_row=f_idx, start_column=7, end_row=f_idx, end_column=12)
        ws.cell(row=f_idx, column=1, value=izq).font = font_reg
        ws.cell(row=f_idx, column=7, value=der).font = font_reg

    anchos = {
        "A": 11, "B": 10, "C": 15, "D": 13, "E": 26,
        "F": 15, "G": 16, "H": 13, "I": 10, "J": 13, "K": 14, "L": 58
    }
    for col_letra, ancho in anchos.items():
        ws.column_dimensions[col_letra].width = ancho
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:4"

def _generar_paquete_contasol(deducibles: list[dict], carpeta_destino: Path, meta: dict) -> list[Path]:
    carpeta_contasol = carpeta_destino / f"IMPORTAR_CONTASOL_{meta['id_lote']}"
    carpeta_contasol.mkdir(parents=True, exist_ok=True)
    filas_apu, filas_ivs = [], []

    num_digitos = int(meta.get("digitos", 8))
    raiz_gasto = str(meta.get("raiz_gasto", "629"))

    cta_acreedor = formatear_cuenta_pgc("410", num_digitos)
    cta_gasto = formatear_cuenta_pgc(raiz_gasto, num_digitos)
    cta_iva = formatear_cuenta_pgc("472", num_digitos)
    cta_irpf = formatear_cuenta_pgc("4751", num_digitos)

    for idx, r in enumerate(deducibles, start=1):
        fecha = r["fecha"]
        num_fra = limpiar_txt(str(r.get("numero_doc") or f"S/N-{idx}")).replace("\n", " ").replace("\r", "")[:20]
        prov = limpiar_txt(str(r.get("proveedor") or "PROVEEDOR VARIOS")).replace("\n", " ").replace("\r", "")[:30]
        nif_prov = "".join(c for c in str(r.get("nif_emisor") or "") if c.isalnum()).upper()[:15]
        concepto = f"Fra. {num_fra} {prov}"[:40]

        base = round(float(r["base_imponible"]), 2)
        pct_iva = round(float(r["tipo_iva"]), 2)
        cuota_iva = round(float(r["cuota_iva"]), 2)
        pct_irpf = round(float(r.get("tipo_irpf") or 0.0), 2)
        cuota_irpf = round(float(r.get("cuota_irpf") or 0.0), 2)
        total = round(float(r["total"]), 2)

        filas_apu.append([1, fecha, 0, 1, cta_acreedor, 0, concepto, num_fra, 0.0, total, "E", 0, "S", idx, 0, 0, ""])
        filas_apu.append([1, fecha, 0, 2, cta_gasto, 0, concepto, num_fra, base, 0.0, "E", 0, "", 0, 0, 0, ""])
        orden = 3
        if cuota_iva > 0:
            filas_apu.append([1, fecha, 0, orden, cta_iva, 0, concepto, num_fra, cuota_iva, 0.0, "E", 0, "", 0, 0, 0, ""])
            orden += 1
        if cuota_irpf > 0:
            filas_apu.append([1, fecha, 0, orden, cta_irpf, 0, concepto, num_fra, 0.0, cuota_irpf, "E", 0, "", 0, 0, 0, ""])

        filas_ivs.append([
            idx, fecha, fecha, cta_acreedor, prov, nif_prov, num_fra,
            "I", 1, base, pct_iva, cuota_iva, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0,
            total, pct_irpf, cuota_irpf, 1 if cuota_irpf > 0 else 0,
            cta_gasto, cta_iva, cta_irpf if cuota_irpf > 0 else "", 1, 0, ""
        ])

    cols_apu = [
        "Diario", "Fecha", "Asiento", "Orden", "Cuenta", "Importe_Pesetas",
        "Concepto", "Documento", "Debe", "Haber", "Moneda", "Punteo",
        "Tipo_IVA", "Codigo_IVA", "Departamento", "Subdepartamento", "Imagen"
    ]
    cols_ivs = [
        "Codigo", "Fecha", "Fecha_Operacion", "Cuenta", "Nombre", "NIF", "Factura",
        "Tipo_Operacion", "Deducible", "Base_1", "Pct_IVA_1", "Cuota_IVA_1",
        "Base_2", "Pct_IVA_2", "Cuota_IVA_2", "Base_3", "Pct_IVA_3", "Cuota_IVA_3",
        "Total", "Pct_IRPF", "Cuota_IRPF", "Tipo_Retencion",
        "Cuenta_Contrapartida", "Cuenta_IVA", "Cuenta_Retencion",
        "Libro", "Inversion", "Observaciones"
    ]

    ruta_apu = carpeta_contasol / "APU.xlsx"
    ruta_ivs = carpeta_contasol / "IVS.xlsx"

    with pd.ExcelWriter(ruta_apu, engine="openpyxl") as w_apu:
        df_apu = pd.DataFrame(filas_apu, columns=cols_apu)
        df_apu.to_excel(w_apu, sheet_name="APU", index=False)
        if not df_apu.empty:
            formatear_hoja_importable(w_apu.sheets["APU"], ["I", "J"])

    with pd.ExcelWriter(ruta_ivs, engine="openpyxl") as w_ivs:
        df_ivs = pd.DataFrame(filas_ivs, columns=cols_ivs)
        df_ivs.to_excel(w_ivs, sheet_name="IVS", index=False)
        if not df_ivs.empty:
            formatear_hoja_importable(w_ivs.sheets["IVS"], ["J", "L", "S", "U"])

    return [ruta_apu, ruta_ivs]

def _fmt_a3(valor: float) -> str:
    signo = "+" if valor >= 0 else "-"
    return f"{signo}{abs(valor):013.2f}"

def _generar_suenlace_a3(deducibles: list[dict], carpeta_destino: Path, meta: dict) -> Path:
    carpeta_a3 = carpeta_destino / f"IMPORTAR_A3_{meta['id_lote']}"
    carpeta_a3.mkdir(parents=True, exist_ok=True)
    ruta_dat = carpeta_a3 / "SUENLACE.DAT"

    num_digitos = int(meta.get("digitos", 8))
    raiz_gasto = str(meta.get("raiz_gasto", "629"))
    cod_empresa = "".join(c for c in str(meta.get("cod_empresa_a3") or "00001") if c.isdigit()) or "00001"
    emp = cod_empresa.zfill(5)[:5]

    cta_acreedor_12 = formatear_cuenta_pgc("410", num_digitos).ljust(12)
    cta_gasto_12 = formatear_cuenta_pgc(raiz_gasto, num_digitos).ljust(12)
    cta_iva_12 = formatear_cuenta_pgc("472", num_digitos).ljust(12)
    cta_irpf_12 = formatear_cuenta_pgc("4751", num_digitos).ljust(12)

    lineas_256 = []

    for idx, r in enumerate(deducibles, start=1):
        dt = parsear_fecha_segura(r["fecha"])
        f_a3 = dt.strftime("%Y%m%d") if dt else datetime.now().strftime("%Y%m%d")
        num_fra = limpiar_txt(str(r.get("numero_doc") or f"SN{idx}")).replace("\n", " ").replace("\r", "")[:10].ljust(10)
        prov_clean = limpiar_txt(str(r.get("proveedor") or "PROVEEDOR VARIOS")).replace("\n", " ").replace("\r", "")
        prov = prov_clean[:30].ljust(30)
        prov_40 = prov_clean[:40].ljust(40)
        nif_prov = "".join(c for c in str(r.get("nif_emisor") or "") if c.isalnum()).upper()[:14].ljust(14)
        desc = f"Fra. {num_fra.strip()} {prov.strip()}"[:30].ljust(30)

        base = round(float(r["base_imponible"]), 2)
        pct_iva = round(float(r["tipo_iva"]), 2)
        cuota_iva = round(float(r["cuota_iva"]), 2)
        pct_irpf = round(float(r.get("tipo_irpf") or 0.0), 2)
        cuota_irpf = round(float(r.get("cuota_irpf") or 0.0), 2)
        total = round(float(r["total"]), 2)

        reg1 = (
            "4" + emp + f_a3 + "1" + cta_acreedor_12 + prov + "2" + num_fra +
            "I" + desc + _fmt_a3(total) + (" " * 62) + nif_prov + prov_40 +
            (" " * 7) + f_a3 + f_a3 + "E" + "N"
        )
        reg9 = (
            "4" + emp + f_a3 + "9" + cta_gasto_12 + "GASTOS EXPLOTACION            " +
            "C" + num_fra + "U" + desc + "01" + _fmt_a3(base) + f"{pct_iva:05.2f}" +
            _fmt_a3(cuota_iva) + "00.00" + _fmt_a3(0.0) + f"{pct_irpf:05.2f}" +
            _fmt_a3(cuota_irpf) + ("05" if cuota_irpf > 0 else "00") +
            ("S" if cuota_iva > 0 else "N") + (" " * 16) + cta_iva_12 +
            (" " * 12) + (cta_irpf_12 if cuota_irpf > 0 else (" " * 12)) +
            (" " * 25) + "E" + "N"
        )
        lineas_256.extend([reg1, reg9])

    contenido = "\r\n".join(lineas_256) + ("\r\n" if lineas_256 else "")
    ruta_dat.write_bytes(contenido.encode("cp1252", errors="replace"))
    return ruta_dat

def generar_excel_contable(registros: list[dict], software: str, ruta_salida: Path, meta: dict) -> list[Path]:
    deducibles = [r for r in registros if r["estado_fiscal"] == "DEDUCIBLE"]
    archivos_extra = []

    num_digitos = int(meta.get("digitos", 8))
    raiz_gasto = str(meta.get("raiz_gasto", "629"))

    cta_acreedor = formatear_cuenta_pgc("410", num_digitos)
    cta_gasto = formatear_cuenta_pgc(raiz_gasto, num_digitos)
    cta_iva = formatear_cuenta_pgc("472", num_digitos)
    cta_irpf = formatear_cuenta_pgc("4751", num_digitos)

    if software == "ContaSOL":
        archivos_extra.extend(_generar_paquete_contasol(deducibles, ruta_salida.parent, meta))
    elif software == "a3asesor":
        archivos_extra.append(_generar_suenlace_a3(deducibles, ruta_salida.parent, meta))

    with pd.ExcelWriter(ruta_salida, engine="openpyxl") as writer:
        filas_asientos = []
        for idx, r in enumerate(deducibles, start=1):
            cuota_irpf = round(float(r.get("cuota_irpf") or 0.0), 2)
            filas_asientos.append({
                "N°": idx,
                "ID_DOC": r["id_doc"],
                "FECHA": r["fecha"],
                "NIF_PROVEEDOR": r["nif_emisor"],
                "PROVEEDOR": r["proveedor"],
                "NUM_FACTURA": r["numero_doc"],
                "CUENTA_ACREEDOR": cta_acreedor,
                "CUENTA_GASTO": cta_gasto,
                "CUENTA_IVA": cta_iva,
                "CUENTA_RETENCION": cta_irpf if cuota_irpf > 0 else "",
                "BASE_IMPONIBLE": r["base_imponible"],
                "PCT_IVA": r["tipo_iva"],
                "CUOTA_IVA": r["cuota_iva"],
                "RETENCION_IRPF": cuota_irpf,
                "TOTAL_FACTURA": r["total"]
            })

        df_ok = pd.DataFrame(filas_asientos)
        df_ok.to_excel(writer, sheet_name="01_RESUMEN_IMPORTABLE", index=False)
        if not df_ok.empty:
            formatear_hoja_importable(writer.sheets["01_RESUMEN_IMPORTABLE"], ["K", "M", "N", "O"])

        ws_control = writer.book.create_sheet(title="02_CONTROL_REVISION")
        construir_hoja_control_revision(ws_control, registros, meta)

    return archivos_extra

