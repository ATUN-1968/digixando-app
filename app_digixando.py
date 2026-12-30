from __future__ import annotations

import hashlib
import io
import smtplib
import tempfile
import zipfile
from datetime import datetime
from email.message import EmailMessage
from pathlib import Path

import pandas as pd
import streamlit as st

from control_creditos import (
    consultar_saldo,
    descontar_creditos,
    verificar_acceso_y_saldo,
)
from generador_pdf_digixando import crear_pdf_revision_gestoria, limpiar_txt
from procesar_lote import (
    analizar_lote,
    deducir_trimestre_lote,
    generar_excel_contable,
)

st.set_page_config(
    page_title="Digixando.es | Filtro Previo LIVA y Enlace Contable",
    page_icon="🧾",
    layout="wide",
)

st.markdown(
    """
    <style>
    div.stDownloadButton > button[kind="primary"] {
        background-color: #16A34A !important;
        border-color: #15803D !important;
        color: #FFFFFF !important;
        font-weight: 700 !important;
    }
    div.stDownloadButton > button[kind="primary"]:hover {
        background-color: #15803D !important;
    }
    div.stDownloadButton > button[kind="secondary"] {
        background-color: #DC2626 !important;
        border-color: #B91C1C !important;
        color: #FFFFFF !important;
        font-weight: 700 !important;
    }
    div.stDownloadButton > button[kind="secondary"]:hover {
        background-color: #B91C1C !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

SOFTWARES_CONTABLES = [
    "ContaSOL",
    "a3asesor (Wolters Kluwer)",
    "Sage 50 / Sage Despachos",
    "Holded",
    "ClassicConta",
    "Logic Class",
    "Otros programas contables",
]

def _normalizar_software(nombre_ui: str) -> str:
    if "ContaSOL" in nombre_ui:
        return "ContaSOL"
    if "a3asesor" in nombre_ui:
        return "a3asesor"
    if "Sage" in nombre_ui:
        return "Sage 50"
    return "Estandar"

st.title("🧾 Digixando.es | Filtro Previo LIVA y Enlace Contable")
st.caption(
    "Digitalización masiva de lotes · Separación de afectos, TPV sin factura y tickets sin NIF · Descarga nativa inmediata"
)

with st.sidebar:
    st.header("1. Identificación del Despacho")
    email_despacho = st.text_input(
        "Email del Despacho *",
        placeholder="ejemplo@tuasesoria.es",
    ).strip().lower()
    nombre_despacho = st.text_input(
        "Nombre de la Gestoría / Asesoría *",
        placeholder="ASESORIA FISCAL MADRID SL",
    ).strip()
    pin_despacho = st.text_input(
        "PIN de Seguridad (Solo cuentas con recarga)",
        type="password",
        max_chars=4,
        help="Los primeros 50 documentos de cortesía no requieren PIN.",
    ).strip()

    if email_despacho and "@" in email_despacho and nombre_despacho:

        saldo_vista = consultar_saldo(email_despacho, nombre_despacho or email_despacho)
        if saldo_vista > 0:
            st.success(f"Saldo disponible: **{saldo_vista} documentos** (sin caducidad)")
        else:
            st.error("Saldo agotado (0 documentos). Contacta para recargar paquete.")

    st.divider()
    st.header("2. Datos del Cliente / Autónomo")
    nombre_cliente = st.text_input(
        "Titular / Empresa Revisada *",
        placeholder="RESTAURANTE EJEMPLO SL",
    ).strip()
    nif_cliente = st.text_input(
        "NIF / CIF del Cliente Receptor *",
        placeholder="B87654321",
    ).strip().upper()
    software_ui = st.selectbox(
        "Programa Contable Destino",
        SOFTWARES_CONTABLES,
        index=0,
    )

    st.divider()
    st.caption("Cumplimiento RGPD (Art. 28): Los archivos se procesan en memoria temporal aislada y se destruyen al instante.")
def _enviar_copia_gestor(
    email_destino: str,
    nombre_gestoria: str,
    cliente: str,
    nif: str,
    trimestre: str,
    software_label: str,
    total_docs: int,
    deducibles: int,
    excluidos: int,
    saldo_restante: int,
    pin_despacho: str,
    archivos_adjuntos: list[tuple[str, bytes]],
) -> bool:
    try:
        try:
            email_pass = str(st.secrets["EMAIL_PASS"]).strip()
        except Exception:
            ruta_claves = Path(__file__).resolve().parent / "claves.txt"
            if not ruta_claves.exists():
                return False
            claves = dict(l.strip().split("=", 1) for l in ruta_claves.read_text(encoding="utf-8").splitlines() if "=" in l)
            email_pass = claves.get("EMAIL_PASS", "").strip()

        if not email_pass:
            return False

        msg = EmailMessage()
        msg["From"] = "Digixando.es <contacto@digixando.es>"
        msg["To"] = email_destino
        msg["Subject"] = f"Enlace Contable {software_label} + Informe LIVA | {cliente} ({trimestre})"
        msg.set_content(
            f"Hola {nombre_gestoria},\n\n"
            f"Adjunto tienes los archivos directos procesados para {cliente} ({nif}) - Periodo {trimestre}:\n"
            f"- Programa destino: {software_label}\n"
            f"- Documentos procesados: {total_docs} ({deducibles} deducibles / {excluidos} en revision)\n"
            f"- Saldo restante en tu despacho: {saldo_restante} creditos (PIN despacho: {pin_despacho})\n\n"
            f"Un saludo,\nEquipo Digixando.es"
        )
        for nom_arch, data_arch in archivos_adjuntos:
            msg.add_attachment(
                data_arch,
                maintype="application",
                subtype="octet-stream",
                filename=nom_arch,
            )

        servidor = "smtp." + "dondominio.com"
        with smtplib.SMTP_SSL(servidor, 465, timeout=12) as smtp:
            smtp.login("contacto@digixando.es", email_pass)
            smtp.send_message(msg)
        return True

    except Exception:
        return False

col_up1, col_up2 = st.columns([2, 1])
with col_up1:
    archivos_subidos = st.file_uploader(
        "📂 Sube tus facturas, tickets o archivos ZIP del lote (hasta 50 documentos de un golpe)",
        type=["jpg", "jpeg", "png", "webp", "pdf", "zip"],
        accept_multiple_files=True,
    )
with col_up2:
    st.markdown("**Cómo funciona (15-20 seg.):**")
    st.markdown(
        "1. Rellena el email del despacho y datos del cliente a la izquierda.\n"
        "2. Sube todas las fotos, PDFs o un ZIP de un solo golpe.\n"
        "3. Descarga al instante tus archivos listos para importar."
    )

if st.button("🚀 Procesar Lote y Generar Enlace Contable", type="primary", use_container_width=True):
    if not email_despacho or "@" not in email_despacho:
        st.error("Introduce un Email del Despacho válido en la barra lateral para activar o consultar tus créditos.")
        st.stop()
    if not nombre_despacho:
        st.error("Introduce el Nombre de la Gestoría / Asesoría en la barra lateral.")
        st.stop()

    if not nombre_cliente or not nif_cliente:
        st.error("Introduce el Titular/Empresa y el NIF del Cliente en la barra lateral.")
        st.stop()
    if not archivos_subidos:
        st.warning("Sube al menos una imagen, PDF o archivo ZIP para procesar.")
        st.stop()

    huella_lote = hashlib.sha256(
        (
            email_despacho
            + nif_cliente
            + software_ui
            + "".join(f.name + str(f.size) for f in archivos_subidos)
        ).encode()
    ).hexdigest()

    if st.session_state.get("ultima_huella") == huella_lote and "resultado_digixando" in st.session_state:
        st.warning("ℹ️ Este lote ya fue procesado hace un momento (no se han vuelto a descontar créditos). Usa los botones de abajo.")
    else:
        acceso_ok, msg_acceso, datos_gest = verificar_acceso_y_saldo(
            email_despacho,
            nombre_despacho or email_despacho,
            pin_despacho,
        )
        if not acceso_ok:
            st.error(f"🔒 {msg_acceso}")
            st.stop()

        saldo_actual = int(datos_gest["saldo"])
        if saldo_actual <= 0:
            st.error(
                "❌ Saldo agotado (0 créditos disponibles). Para seguir procesando lotes sin caducidad, "
                "solicita tu Paquete Medio (1.000 créditos · 150 € + IVA) o Paquete Grande (2.500 créditos · 300 € + IVA) "
                "en contacto@digixando.es o WhatsApp 628 275 750."
            )
            st.stop()

        software_interno = _normalizar_software(software_ui)
        extensiones_validas = {".jpg", ".jpeg", ".png", ".webp", ".pdf"}

        with st.spinner("Analizando documentos con Filtro Previo LIVA y generando enlace contable..."):
            with tempfile.TemporaryDirectory() as dir_temp_str:
                carpeta_temp = Path(dir_temp_str)
                carpeta_entrada = carpeta_temp / "entrada"
                carpeta_salida = carpeta_temp / "salida"
                carpeta_entrada.mkdir(parents=True, exist_ok=True)
                carpeta_salida.mkdir(parents=True, exist_ok=True)

                for archivo in archivos_subidos:
                    nombre_up = Path(archivo.name).name
                    if nombre_up.lower().endswith(".zip"):
                        with zipfile.ZipFile(io.BytesIO(archivo.getvalue())) as zf:
                            for info in zf.infolist():
                                if not info.is_dir():
                                    interno = Path(info.filename).name
                                    if Path(interno).suffix.lower() in extensiones_validas:
                                        (carpeta_entrada / interno).write_bytes(zf.read(info.filename))
                    else:
                        if Path(nombre_up).suffix.lower() in extensiones_validas:
                            (carpeta_entrada / nombre_up).write_bytes(archivo.getvalue())

                ficheros_listos = [f for f in carpeta_entrada.iterdir() if f.is_file()]
                if not ficheros_listos:
                    st.warning("No se encontraron imágenes o PDFs válidos dentro de los archivos subidos.")
                    st.stop()

                if len(ficheros_listos) > saldo_actual:
                    st.error(
                        f"⚠️ Has subido {len(ficheros_listos)} archivos, pero tu saldo actual es de {saldo_actual} créditos. "
                        "Reduce el lote o recarga un paquete sin caducidad."
                    )
                    st.stop()

                registros = analizar_lote(carpeta_entrada, nif_cliente)
                if not registros:
                    st.warning("No se pudieron extraer documentos legibles de las imágenes subidas.")
                    st.stop()

                trimestre_auto = deducir_trimestre_lote(registros)
                ahora = datetime.now()
                id_lote = ahora.strftime("%Y%m%d-%H%M%S")
                fecha_proc = ahora.strftime("%d/%m/%Y")
                slug = limpiar_txt(nombre_cliente).replace(" ", "_")

                meta = {
                    "despacho": datos_gest["nombre"],
                    "cliente": nombre_cliente,
                    "nif": nif_cliente,
                    "trimestre": trimestre_auto,
                    "id_lote": id_lote,
                    "fecha_procesado": fecha_proc,
                    "software": software_ui,
                }

                ruta_excel = carpeta_salida / f"Control_LIVA_{software_interno}_{slug}_{trimestre_auto.replace(' ', '')}.xlsx"
                archivos_nativos = generar_excel_contable(registros, software_interno, ruta_excel, meta)
                pdf_bytes = crear_pdf_revision_gestoria(meta, registros)
                pdf_nombre = f"Informe_Revision_LIVA_{slug}_{trimestre_auto.replace(' ', '')}.pdf"

                zip_buffer = io.BytesIO()
                with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zout:
                    zout.write(ruta_excel, arcname=ruta_excel.name)
                    zout.writestr(pdf_nombre, pdf_bytes)
                    for nativo in archivos_nativos:
                        if nativo.exists():
                            zout.write(nativo, arcname=f"IMPORTAR_{software_interno.upper()}/{nativo.name}")

                deducibles_cnt = sum(1 for r in registros if r["estado_fiscal"] == "DEDUCIBLE")
                excluidos_cnt = len(registros) - deducibles_cnt

                nuevo_saldo = descontar_creditos(
                    email_despacho,
                    datos_gest["nombre"],
                    len(registros),
                    f"{nombre_cliente} ({trimestre_auto})",
                    deducibles=deducibles_cnt,
                    excluidos=excluidos_cnt,
                    software=software_ui,
                )

                # Crear carpeta del despacho en 1-GESTORIAS (sin guardar facturas por RGPD)
                try:
                    carpeta_raiz_gest = Path(__file__).resolve().parent.parent / "1-GESTORIAS" / limpiar_txt(datos_gest["nombre"])
                    carpeta_raiz_gest.mkdir(parents=True, exist_ok=True)
                    (carpeta_raiz_gest / f"Lote_{id_lote}_{slug}.txt").write_text(
                        f"Despacho: {datos_gest['nombre']} ({email_despacho})\n"
                        f"Cliente: {nombre_cliente} ({nif_cliente}) | Periodo: {trimestre_auto}\n"
                        f"Programa: {software_ui} | Docs: {len(registros)} ({deducibles_cnt} OK / {excluidos_cnt} Frenados)\n"
                        f"Saldo restante: {nuevo_saldo} creditos\n",
                        encoding="utf-8",
                    )
                except Exception:
                    pass

                adjuntos_sueltos = [
                    (pdf_nombre, pdf_bytes),
                    (ruta_excel.name, ruta_excel.read_bytes()),
                ]
                for nativo in archivos_nativos:
                    if nativo.exists():
                        adjuntos_sueltos.append((nativo.name, nativo.read_bytes()))

                zip_nombre = f"Digixando_{slug}_{trimestre_auto.replace(' ', '')}.zip"
                correo_enviado = _enviar_copia_gestor(
                    email_despacho,
                    datos_gest["nombre"],
                    nombre_cliente,
                    nif_cliente,
                    trimestre_auto,
                    software_ui,
                    len(registros),
                    deducibles_cnt,
                    excluidos_cnt,
                    nuevo_saldo,
                    datos_gest["pin"],
                    adjuntos_sueltos,
                )

                nativos_dict = {}
                for nativo in archivos_nativos:
                    if nativo.exists():
                        nativos_dict[nativo.name] = nativo.read_bytes()

                st.session_state["ultima_huella"] = huella_lote
                st.session_state["descargados_ids"] = set()
                st.session_state["resultado_digixando"] = {
                    "registros": registros,
                    "meta": meta,
                    "email_destino": email_despacho,
                    "correo_enviado": correo_enviado,
                    "excel_bytes": ruta_excel.read_bytes(),
                    "excel_name": ruta_excel.name,
                    "pdf_bytes": pdf_bytes,
                    "pdf_name": pdf_nombre,
                    "nativos": nativos_dict,
                    "zip_bytes": zip_buffer.getvalue(),
                    "zip_name": zip_nombre,
                    "nuevo_saldo": nuevo_saldo,
                }

def _marcar_descargado(id_btn: str):
    desc = st.session_state.get("descargados_ids", set())
    desc.add(id_btn)
    st.session_state["descargados_ids"] = desc

if "resultado_digixando" in st.session_state:
    res = st.session_state["resultado_digixando"]
    registros = res["registros"]
    meta = res["meta"]
    df_all = pd.DataFrame(registros)

    df_ok = df_all[df_all["estado_fiscal"] == "DEDUCIBLE"].copy()
    df_rev = df_all[df_all["estado_fiscal"] != "DEDUCIBLE"].copy()

    st.success(
        f"✅ Lote procesado al instante ({len(registros)} documentos únicos · Periodo {meta['trimestre']}). "
        f"Saldo restante en despacho: **{res['nuevo_saldo']} créditos**."
    )

    if res.get("correo_enviado"):
        st.info(
            f"📧 Hemos enviado también una copia de estos archivos a su correo ({res['email_destino']}) para su archivo."
        )

    st.subheader("📥 Descarga directa de archivos (Verde: Listo · Rojo: Ya descargado)")
    descargados = st.session_state.get("descargados_ids", set())

    nativos = res.get("nativos", {})
    if nativos:
        cols_nat = st.columns(len(nativos))
        for idx_n, (nom_nat, bytes_nat) in enumerate(nativos.items()):
            id_n = f"nat_{nom_nat}"
            ya_n = id_n in descargados
            with cols_nat[idx_n]:
                st.download_button(
                    label=f"⚠️ Ya descargado: {nom_nat}" if ya_n else f"✅ Descargar {nom_nat}",
                    data=bytes_nat,
                    file_name=nom_nat,
                    type="secondary" if ya_n else "primary",
                    key=f"btn_{id_n}",
                    on_click=_marcar_descargado,
                    args=(id_n,),
                    use_container_width=True,
                )

    col_d1, col_d2, col_d3 = st.columns(3)
    with col_d1:
        ya_pdf = "btn_pdf" in descargados
        st.download_button(
            label="⚠️ Ya descargado: Informe PDF" if ya_pdf else "✅ Descargar Informe PDF",
            data=res["pdf_bytes"],
            file_name=res["pdf_name"],
            mime="application/pdf",
            type="secondary" if ya_pdf else "primary",
            key="dl_pdf",
            on_click=_marcar_descargado,
            args=("btn_pdf",),
            use_container_width=True,
        )
    with col_d2:
        ya_xls = "btn_xls" in descargados
        st.download_button(
            label="⚠️ Ya descargado: Hoja Control LIVA" if ya_xls else "✅ Descargar Hoja Control LIVA",
            data=res["excel_bytes"],
            file_name=res["excel_name"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="secondary" if ya_xls else "primary",
            key="dl_xls",
            on_click=_marcar_descargado,
            args=("btn_xls",),
            use_container_width=True,
        )
    with col_d3:
        ya_zip = "btn_zip" in descargados
        st.download_button(
            label="⚠️ Ya descargado: Todo (.ZIP)" if ya_zip else "✅ Descargar Todo (.ZIP)",
            data=res["zip_bytes"],
            file_name=res["zip_name"],
            mime="application/zip",
            type="secondary" if ya_zip else "primary",
            key="dl_zip",
            on_click=_marcar_descargado,
            args=("btn_zip",),
            use_container_width=True,
        )

    st.divider()
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Documentos Leídos", f"{len(registros)} docs")
    k2.metric("Base Deducible (OK)", f"{df_ok['base_imponible'].sum():,.2f} €")
    k3.metric("IVA Deducible (Mod. 303)", f"{df_ok['cuota_iva'].sum():,.2f} €")
    k4.metric("IVA Frenado / Revisión", f"{df_rev['cuota_iva'].sum():,.2f} €")

    t1, t2 = st.tabs([
        f"✅ Deducibles listos para {meta['software']} ({len(df_ok)})",
        f"🚨 Excluidos y Revisión Documental LIVA ({len(df_rev)})",
    ])

    with t1:
        st.caption(f"Asientos verificados que cumplen requisitos formales LIVA (Art. 97) listos para importar en {meta['software']}.")
        st.dataframe(df_ok, use_container_width=True, hide_index=True)

    with t2:
        st.caption("Resguardos TPV sin factura, albaranes, duplicados o tickets sin NIF frenados antes del Modelo 303.")
        st.dataframe(df_rev, use_container_width=True, hide_index=True)

if st.query_params.get("admin") == "1":
    with st.sidebar:
        st.divider()
        with st.expander("🔐 Administración Digixando", expanded=True):
            intentos = st.session_state.get("admin_intentos", 0)
            if intentos >= 3:
                st.error("⛔ Acceso bloqueado por seguridad tras 3 intentos fallidos.")
            else:
                clave_admin = st.text_input("Clave Admin", type="password", key="admin_pwd")
                clave_real = ""
                try:
                    clave_real = str(st.secrets["EMAIL_PASS"]).strip()
                except Exception:
                    pass
                if clave_admin:
                    if clave_real and clave_admin == clave_real:
                        st.session_state["admin_intentos"] = 0
                        from control_creditos import _conectar, registrar_pago, inicializar_db, generar_panel_html, ARCHIVO_HTML
                        inicializar_db()
                        with _conectar() as conn:
                            gests = conn.execute("SELECT email, nombre, pin, comprados, consumidos, saldo FROM gestorias ORDER BY ultima_actividad DESC").fetchall()
                        if gests:
                            st.caption(f"Total despachos registrados: **{len(gests)}**")
                            df_gest = pd.DataFrame([dict(g) for g in gests])
                            st.dataframe(df_gest[["nombre", "saldo", "pin", "email"]], use_container_width=True, hide_index=True)

                            opciones = {f"{g['nombre']} ({g['saldo']} cred.)": g["email"] for g in gests}
                            sel_label = st.selectbox("Selecciona Gestoría", list(opciones.keys()))
                            paq_sel = st.radio(
                                "Movimiento / Recarga",
                                [
                                    "Paquete Medio (+1.000 cred · 150 €)",
                                    "Paquete Grande (+2.500 cred · 300 €)",
                                    "Ajuste manual de créditos",
                                ],
                            )
                            cred_manual = 50
                            if "manual" in paq_sel:
                                cred_manual = st.number_input("Créditos a sumar", min_value=1, max_value=50000, value=50, step=10)

                            if st.button("✅ Confirmar Recarga / Ajuste", use_container_width=True):
                                if "Medio" in paq_sel:
                                    registrar_pago(opciones[sel_label], 1000, "150,00 EUR + IVA", "Compra Paquete Medio")
                                elif "Grande" in paq_sel:
                                    registrar_pago(opciones[sel_label], 2500, "300,00 EUR + IVA", "Compra Paquete Grande")
                                else:
                                    registrar_pago(opciones[sel_label], int(cred_manual), "0,00 EUR (Ajuste)", "Ajuste manual admin")
                                st.success("¡Saldo actualizado! Recarga (F5) para ver la tabla al día.")

                            generar_panel_html()
                            if ARCHIVO_HTML.exists():
                                st.download_button(
                                    label="📥 Descargar Contabilidad (.HTML)",
                                    data=ARCHIVO_HTML.read_bytes(),
                                    file_name="PANEL_CONTABILIDAD_DIGIXANDO.html",
                                    mime="text/html",
                                    use_container_width=True,
                                )
                    else:
                        st.session_state["admin_intentos"] = intentos + 1
                        st.warning(f"Clave incorrecta ({intentos + 1}/3 intentos).")


