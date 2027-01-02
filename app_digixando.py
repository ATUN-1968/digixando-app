from __future__ import annotations

import hashlib
import io
import re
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
    enviar_confirmacion_recarga_gestoria,
    exportar_contabilidad_excel_bytes,
    guardar_preferencias_gestoria,
    obtener_preferencias_gestoria,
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
    @import url('https://googleapis.com');

    html, body, [class*="css"] {
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
    }

    /* Ocultar barra inferior derecha y menús internos de Streamlit */
    [data-testid="stStatusWidget"],
    .viewerBadge_container__1QSob,
    .viewerBadge_link__1S137,
    #MainMenu,
    footer,
    header[data-testid="stHeader"] {
        background: transparent !important;
    }
    [data-testid="stStatusWidget"],
    .viewerBadge_container__1QSob,
    .viewerBadge_link__1S137,
    #MainMenu,
    footer {
        display: none !important;
        visibility: hidden !important;
    }

    /* Cabecera Ejecutiva Futurista */
    .hero-digixando {
        background: linear-gradient(135deg, #090D16 0%, #0F172A 55%, #1E293B 100%);
        border: 1px solid rgba(56, 189, 248, 0.25);
        border-radius: 14px;
        padding: 22px 26px;
        margin-bottom: 18px;
        box-shadow: 0 10px 28px -8px rgba(15, 23, 42, 0.35);
        color: #F8FAFC;
    }
    .hero-badge {
        display: inline-block;
        background: rgba(14, 165, 233, 0.16);
        border: 1px solid rgba(56, 189, 248, 0.45);
        color: #38BDF8;
        font-size: 0.74rem;
        font-weight: 700;
        letter-spacing: 0.06em;
        text-transform: uppercase;
        padding: 4px 10px;
        border-radius: 999px;
        margin-bottom: 8px;
    }
    .hero-title {
        font-size: 1.65rem;
        font-weight: 800;
        letter-spacing: -0.02em;
        color: #FFFFFF;
        margin: 0 0 6px 0;
    }
    .hero-sub {
        color: #94A3B8;
        font-size: 0.92rem;
        margin: 0;
    }

    /* Tarjetas de 3 pasos */
    .paso-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-top: 3px solid #0284C7;
        border-radius: 12px;
        padding: 14px 16px;
        height: 100%;
        box-shadow: 0 4px 14px -4px rgba(15, 23, 42, 0.06);
    }
    .paso-num {
        display: inline-block;
        background: #0F172A;
        color: #38BDF8;
        font-weight: 800;
        font-size: 0.75rem;
        padding: 2px 8px;
        border-radius: 6px;
        margin-bottom: 6px;
    }
    .paso-titulo {
        font-weight: 700;
        color: #0F172A;
        font-size: 0.96rem;
        margin-bottom: 4px;
    }
    .paso-texto {
        color: #475569;
        font-size: 0.84rem;
        line-height: 1.45;
        margin: 0;
    }

    /* Ficha de ajuste activo en sidebar */
    .ficha-ajuste {
        background: linear-gradient(135deg, #F0FDF4 0%, #ECFDF5 100%);
        border: 1px solid #86EFAC;
        border-left: 4px solid #16A34A;
        border-radius: 10px;
        padding: 11px 13px;
        color: #14532D;
        font-size: 0.86rem;
        margin-bottom: 8px;
    }

          /* Paleta Ejecutiva: Azules + Violeta (.ZIP) -> Vino Tinto al hacer clic */
    div.stButton > button[kind="primary"] {
        background: linear-gradient(135deg, #1D4ED8 0%, #1E40AF 100%) !important;
        border: none !important;
        color: #FFFFFF !important;
        font-weight: 700 !important;
        border-radius: 8px !important;
        box-shadow: 0 4px 12px rgba(29, 78, 216, 0.25) !important;
    }
    div.stButton > button[kind="primary"]:hover {
        filter: brightness(1.08);
    }
       div.stButton > button[kind="secondary"] {
        background: linear-gradient(135deg, #9D4E63 0%, #833B4E 100%) !important;
        border: none !important;
        color: #FFFFFF !important;
        font-weight: 700 !important;
        border-radius: 8px !important;
    }
    /* Boton Ajustar programa del sidebar en Azul suave */
    section[data-testid="stSidebar"] div.stButton > button[kind="secondary"] {
        background: #EFF6FF !important;
        border: 1px solid #93C5FD !important;
        color: #1D4ED8 !important;
        font-weight: 600 !important;
    }
    section[data-testid="stSidebar"] div.stButton > button[kind="secondary"]:hover {
        background: #DBEAFE !important;
        border-color: #3B82F6 !important;
    }
    /* Botones de descarga individual en Azul acero uniforme */
    div.stDownloadButton > button[kind="primary"] {
        background: linear-gradient(135deg, #0284C7 0%, #0369A1 100%) !important;
        border: none !important;
        color: #FFFFFF !important;
        font-weight: 700 !important;
        border-radius: 8px !important;
        box-shadow: 0 4px 12px rgba(2, 132, 199, 0.25) !important;
    }
    div.stDownloadButton > button[kind="primary"]:hover {
        filter: brightness(1.06);
    }
    /* Boton resumen ZIP (tercera columna de descargas) en Morado oscuro ejecutivo */
    div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"]:nth-child(3) div.stDownloadButton > button[kind="primary"] {
        background: linear-gradient(135deg, #4C1D95 0%, #3B0764 100%) !important;
        box-shadow: 0 4px 12px rgba(76, 29, 149, 0.28) !important;
    }
    /* Cualquier descarga ya pulsada pasa a Vino Tinto suave */
    div.stDownloadButton > button[kind="secondary"] {
        background: linear-gradient(135deg, #9D4E63 0%, #833B4E 100%) !important;
        border: none !important;
        color: #FFFFFF !important;
        font-weight: 700 !important;
        border-radius: 8px !important;
    }

    /* Confirmación visual sutil en verde menta al rellenar campos de texto (excepto PIN) */
    section[data-testid="stSidebar"] div[data-baseweb="base-input"]:has(input:not([type="password"]):not(:placeholder-shown)) {
        background-color: #F2FBF5 !important;
        border: 1px solid #86EFAC !important;
        transition: all 0.25s ease;
    }
    section[data-testid="stSidebar"] div[data-baseweb="base-input"]:has(input:not([type="password"]):not(:placeholder-shown)) input {
        background-color: transparent !important;
        color: #14532D !important;
        font-weight: 500 !important;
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

OPCIONES_DIGITOS = [7, 8, 9, 10, 11, 12]

OPCIONES_GASTO = {
    "629": "629 - Gastos generales / servicios (Recomendado)",
    "600": "600 - Compras de mercaderías",
}

def _normalizar_software(nombre_ui: str) -> str:
    if "ContaSOL" in nombre_ui:
        return "ContaSOL"
    if "a3asesor" in nombre_ui:
        return "a3asesor"
    if "Sage" in nombre_ui:
        return "Sage 50"
    return "Estandar"

# --- CABECERA EJECUTIVA ---
st.markdown(
    """
        <div class="hero-digixando">
        <div class="hero-badge">Filtro Previo · Facturas Soportadas · LIVA · IRPF · RD 1619/2012</div>
        <div class="hero-title">Digixando.es | Filtro Previo LIVA y Enlace Contable Directo</div>
        <p class="hero-sub">
            Clasificación masiva de facturas soportadas · Separación automática de tickets en un mismo folio, filtro de resguardos TPV sin factura y tickets sin NIF desde lotes en PDF, JPG, PNG, WEBP o ZIP-Lote directo a tu contabilidad.
          </p>
          </div>

    """,
    unsafe_allow_html=True,
)

# --- SIDEBAR: IDENTIFICACION Y AJUSTES GUARDADOS ---
with st.sidebar:
    st.markdown("### 1. Identifica tu Gestoría")
    email_gestoria = st.text_input(
        "Email de la Gestoría *",
        placeholder="ejemplo@tugestoria.es",
    ).strip().lower()
    nombre_gestoria = st.text_input(
        "Nombre de la Gestoría / Asesoría *",
        placeholder="GESTORIA FISCAL MADRID SL",
    ).strip()
    pin_gestoria = st.text_input(
        "PIN de Seguridad (Solo cuentas con recarga)",
        type="password",
        max_chars=4,
        help="Los 50 documentos iniciales de cortesía no requieren PIN.",
    ).strip()

    prefs = obtener_preferencias_gestoria(email_gestoria)
    es_gestoria_recurrente = prefs["existe"]

    if email_gestoria and "@" in email_gestoria and nombre_gestoria:
        saldo_vista = consultar_saldo(email_gestoria, nombre_gestoria)
        if saldo_vista > 0:
            st.success(f"Saldo disponible: **{saldo_vista} documentos** (sin caducidad)")
        else:
            st.error("Saldo agotado (0 documentos). Contacta para recargar paquete.")

    st.divider()
    st.markdown("### 2. Ajusta tu Programa Contable")

    if "editar_ajustes_activo" not in st.session_state:
        st.session_state["editar_ajustes_activo"] = False

    idx_soft_default = (
        SOFTWARES_CONTABLES.index(prefs["software_pref"])
        if prefs["software_pref"] in SOFTWARES_CONTABLES
        else 0
    )
    idx_dig_default = (
        OPCIONES_DIGITOS.index(prefs["digitos_pref"])
        if prefs["digitos_pref"] in OPCIONES_DIGITOS
        else 1
    )
    raices_lista = list(OPCIONES_GASTO.keys())
    idx_gasto_default = (
        raices_lista.index(prefs["raiz_gasto_pref"])
        if prefs["raiz_gasto_pref"] in raices_lista
        else 0
    )

    ya_tiene_ajuste = es_gestoria_recurrente or (
    bool(email_gestoria) and st.session_state.get("ajuste_confirmado_email") == email_gestoria
    )
    mostrar_editor = (not ya_tiene_ajuste) or st.session_state["editar_ajustes_activo"]


    if not mostrar_editor:
        software_ui = prefs["software_pref"]
        digitos_pc = prefs["digitos_pref"]
        raiz_gasto = prefs["raiz_gasto_pref"]
        st.markdown(
            f"""
            <div class="ficha-ajuste">
                <strong>✅ Programa ajustado:</strong><br>
                {software_ui} · <strong>{digitos_pc} dígitos</strong> · Cuenta {raiz_gasto}
            </div>
            """,
            unsafe_allow_html=True,
        )
        if st.button("✏️ Ajustar programa", use_container_width=True):
            st.session_state["editar_ajustes_activo"] = True
            st.rerun()
    else:
        software_ui = st.selectbox(
            "Programa Contable Destino",
            SOFTWARES_CONTABLES,
            index=idx_soft_default,
        )
        digitos_pc = st.selectbox(
            "Dígitos del Plan Contable",
            OPCIONES_DIGITOS,
            index=idx_dig_default,
            help="Selecciona cuántos dígitos usan tus subcuentas contables (8 dígitos es el estándar más habitual).",
        )
        gasto_label = st.selectbox(
            "Cuenta de Gasto Habitual",
            list(OPCIONES_GASTO.values()),
            index=idx_gasto_default,
        )
        raiz_gasto = "600" if gasto_label.startswith("600") else "629"

        if email_gestoria and "@" in email_gestoria and nombre_gestoria:
            if st.button("💾 Guardar ajuste para mi gestoría", use_container_width=True):
                guardar_preferencias_gestoria(
                    email_gestoria,
                    nombre_gestoria,
                    software_ui,
                    digitos_pc,
                    raiz_gasto,
                )

                st.session_state["ajuste_confirmado_email"] = email_gestoria               
                st.session_state["editar_ajustes_activo"] = False
                st.success("Ajuste guardado para próximos lotes.")
                st.rerun()

    cod_empresa_a3 = "00001"
    if "a3asesor" in software_ui:
        cod_empresa_a3 = st.text_input(
            "Código Empresa en A3 (5 dígitos)",
            value="00001",
            max_chars=5,
            help="Código numérico con el que tienes dada de alta esta empresa dentro de a3asesor.",
        ).strip() or "00001"

    st.divider()
    st.markdown("### 3. Datos del Cliente / Autónomo")
    nombre_cliente = st.text_input(
        "Titular / Empresa Revisada *",
        placeholder="RESTAURANTE EJEMPLO SL",
    ).strip()
    nif_cliente = st.text_input(
        "NIF / CIF del Cliente Receptor *",
        placeholder="B87654321",
    ).strip().upper()

    st.divider()
    st.caption("Cumplimiento RGPD (Art. 28): Los archivos se procesan en memoria temporal aislada y se destruyen al instante.")
# --- PANEL DE CONTROL EJECUTIVO DEL DUEÑO (?admin=1) ---
if st.query_params.get("admin") == "1":
    st.markdown("### 🔐 Cuadro de Mando Ejecutivo — Dirección Digixando.es")
    intentos = st.session_state.get("admin_intentos", 0)
    if intentos >= 3:
        st.error("⛔ Acceso bloqueado por seguridad tras 3 intentos fallidos.")
    else:
        col_pwd, _ = st.columns([1, 2])
        with col_pwd:
            clave_admin = st.text_input("Contraseña Maestra de Administración", type="password", key="admin_pwd_main")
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
                    gests = [dict(r) for r in conn.execute("SELECT * FROM gestorias ORDER BY ultima_actividad DESC").fetchall()]
                    hists = [dict(r) for r in conn.execute("SELECT * FROM historial ORDER BY id DESC LIMIT 300").fetchall()]

                total_gestorias = len(gests)
                gestorias_pago = sum(1 for g in gests if int(g["comprados"]) > 50)
                docs_comprados_pago = sum(max(0, int(g["comprados"]) - 50) for g in gests)
                docs_cortesia = total_gestorias * 50
                docs_consumidos = sum(int(g["consumidos"]) for g in gests)
                saldo_vivo = sum(int(g["saldo"]) for g in gests)

                facturacion_eur = 0.0
                for h in hists:
                    imp_str = str(h.get("importe", ""))
                    m = re.search(r"(\d+(?:[.,]\d+)?)", imp_str)
                    if m and not str(h.get("tipo", "")).startswith("Paquete Inicial"):
                        facturacion_eur += float(m.group(1).replace(",", "."))

                m1, m2, m3, m4, m5 = st.columns(5)
                m1.metric("Gestorías Alta", f"{total_gestorias}", f"{gestorias_pago} de pago")
                m2.metric("Facturación Bruta", f"{facturacion_eur:,.2f} €")
                m3.metric("Docs Vendidos", f"{docs_comprados_pago:,}", f"+{docs_cortesia} cortesía")
                m4.metric("Docs Procesados", f"{docs_consumidos:,}")
                m5.metric("Saldo Vivo Pendiente", f"{saldo_vivo:,} docs")

                st.divider()
                c_rec, c_exp = st.columns([2, 1])
                with c_rec:
                    st.markdown("#### ⚡ Activar Recarga de Bono (2 clics + Envío automático de PIN)")
                    if gests:
                        opciones = {f"{g['nombre']} ({g['email']}) — Saldo: {g['saldo']} docs": g for g in gests}
                        sel_label = st.selectbox("Selecciona Gestoría", list(opciones.keys()), key="adm_sel_gest")
                        g_sel = opciones[sel_label]

                        r1, r2 = st.columns(2)
                        with r1:
                            paq_sel = st.radio(
                                "Paquete a activar",
                                [
                                    "Paquete Medio (+1.000 docs · 150 € + IVA)",
                                    "Paquete Grande (+2.500 docs · 300 € + IVA)",
                                    "Ajuste manual de documentos",
                                ],
                                key="adm_paq_radio",
                            )
                        with r2:
                            cred_manual = 50
                            if "manual" in paq_sel:
                                cred_manual = st.number_input("Documentos a sumar", min_value=1, max_value=50000, value=50, step=10)
                            notificar_email = st.checkbox("Enviar email de confirmación con PIN al gestor", value=True)

                        if st.button("✅ Confirmar Recarga y Activar Saldo", type="primary", use_container_width=True):
                            if "Medio" in paq_sel:
                                act = registrar_pago(g_sel["email"], 1000, "150,00 EUR + IVA", "Compra Paquete Medio")
                                cred_add, paq_nom = 1000, "Paquete Medio (150 € + IVA)"
                            elif "Grande" in paq_sel:
                                act = registrar_pago(g_sel["email"], 2500, "300,00 EUR + IVA", "Compra Paquete Grande")
                                cred_add, paq_nom = 2500, "Paquete Grande (300 € + IVA)"
                            else:
                                act = registrar_pago(g_sel["email"], int(cred_manual), "0,00 EUR (Ajuste)", "Ajuste manual admin")
                                cred_add, paq_nom = int(cred_manual), "Ajuste de cortesía"

                            msg_ok = f"¡Recarga aplicada a {act['nombre']}! Nuevo saldo: {act['saldo']} docs | PIN: {act['pin']}"
                            if notificar_email:
                                enviado = enviar_confirmacion_recarga_gestoria(
                                    act["email"], act["nombre"], cred_add, int(act["saldo"]), act["pin"], paq_nom
                                )
                                if enviado:
                                    msg_ok += " · Email enviado con su PIN."
                            st.success(msg_ok)

                with c_exp:
                    st.markdown("#### 📊 Exportar Contabilidad")
                    st.caption("Descarga el libro completo de gestorías, saldos y movimientos para tu contabilidad.")
                    generar_panel_html()
                    st.download_button(
                        label="📥 Descargar Contabilidad (.XLSX)",
                        data=exportar_contabilidad_excel_bytes(),
                        file_name=f"Contabilidad_Digixando_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        on_click="ignore",
                        use_container_width=True,
                    )
                    if ARCHIVO_HTML.exists():
                        st.download_button(
                            label="📥 Descargar Informe (.HTML)",
                            data=ARCHIVO_HTML.read_bytes(),
                            file_name="PANEL_CONTABILIDAD_DIGIXANDO.html",
                            mime="text/html",
                            type="secondary",
                            on_click="ignore",
                            use_container_width=True,
                        )

                st.divider()
                st.markdown("#### 🏢 Estado de Gestorías Registradas (Alertas de Saldo)")
                if gests:
                    df_g = pd.DataFrame(gests)
                    df_g["Estado"] = df_g["saldo"].apply(
                        lambda s: "🔴 SIN SALDO" if s <= 0 else ("🟡 SALDO BAJO (<50)" if s < 50 else "🟢 ACTIVA")
                    )
                    df_g["Ajuste"] = df_g.apply(
                        lambda r: f"{r.get('software_pref', 'ContaSOL')} · {r.get('digitos_pref', 8)} díg. · {r.get('raiz_gasto_pref', '629')}",
                        axis=1,
                    )
                    cols_ver = ["Estado", "nombre", "email", "pin", "Ajuste", "comprados", "consumidos", "saldo", "ultima_actividad"]
                    st.dataframe(df_g[cols_ver], use_container_width=True, hide_index=True)

                st.markdown("#### 🧾 Historial Reciente de Compras y Consumos")
                if hists:
                    df_h = pd.DataFrame(hists)
                    st.dataframe(
                        df_h[["fecha", "gestoria", "tipo", "creditos", "importe", "detalle"]],
                        use_container_width=True,
                        hide_index=True,
                    )
                st.divider()
            else:
                st.session_state["admin_intentos"] = intentos + 1
                st.warning(f"Contraseña incorrecta ({intentos + 1}/3 intentos).")
# --- PRIMEROS PASOS Y GUIA RAPIDA (ABIERTA LA PRIMERA VEZ, CERRADA CUANDO YA SE USA) ---
with st.expander(
    "📖 Primeros pasos y guía de importación (Clic para abrir / cerrar)",
        expanded=False,
):
    p1, p2, p3 = st.columns(3)
    with p1:
        st.markdown(
            """
            <div class="paso-card">
                <div class="paso-titulo">🏢 1. Gestoría y Programa</div>
                <p class="paso-texto">Pon tu email (<b>50 docs de cortesía</b>) y ajusta software y dígitos (7–12).</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with p2:
        st.markdown(
            """
            <div class="paso-card">
                <div class="paso-titulo">📄 2. Cliente y Lote</div>
                <p class="paso-texto">Indica titular y NIF, y sube fotos, PDFs o folios con varios tickets.</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with p3:
        st.markdown(
            """
            <div class="paso-card">
                <div class="paso-titulo">📥 3. Descarga Directa</div>
                <p class="paso-texto">Baja al instante los ficheros para importar + Informe LIVA firmado.</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.write("")
    g1, g2 = st.columns(2)
    with g1:
        st.markdown(
            "**Subida masiva inteligente:**\n"
            "- Sube **lotes de una sola vez** (PDF, fotos, JPG, PNG, WEBP o ZIP-lote) 📤.\n"

            "- Filtra automáticamente resguardos TPV sin IVA, albaranes y facturas >400 € sin NIF."
        )
    with g2:
        st.markdown(
            "**Importación directa en 4 clics:**\n"
            "- **ContaSOL:** *Utilidades → Importaciones → Archivos Excel (.xlsx)* (`APU.xlsx` e `IVS.xlsx`).\n"
            "- **a3asesor:** *Utilidades → Importación / Exportación → Enlace Contable* (`SUENLACE.DAT`).\n"
            "- **Sage 50 / Holded / Otros:** Importar Excel desde la pestaña `01_RESUMEN_IMPORTABLE`."
        )

archivos_subidos = st.file_uploader(
    "📤 Sube lotes de una sola vez (PDF, fotos, JPG, PNG, WEBP o ZIP-lote)",
    type=["jpg", "jpeg", "png", "webp", "pdf", "zip"],
    accept_multiple_files=True,
)

huella_actual = ""
if archivos_subidos:
    huella_actual = hashlib.sha256(
        (
            email_gestoria
            + nif_cliente
            + software_ui
            + str(digitos_pc)
            + raiz_gasto
            + "".join(f.name + str(f.size) for f in archivos_subidos)
        ).encode()
    ).hexdigest()

lote_ya_procesado = bool(
    huella_actual
    and st.session_state.get("ultima_huella") == huella_actual
    and "resultado_digixando" in st.session_state
)

if st.button(
    "✅ Lote Procesado" if lote_ya_procesado else "🚀 Procesar Lote",
    type="secondary" if lote_ya_procesado else "primary",
    use_container_width=True,
):
    if not email_gestoria or "@" not in email_gestoria:
        st.error("Introduce un Email de la Gestoría válido en la barra lateral para activar o consultar tus documentos.")
        st.stop()
    if not nombre_gestoria:
        st.error("Introduce el Nombre de la Gestoría / Asesoría en la barra lateral.")
        st.stop()
    if not nombre_cliente or not nif_cliente:
        st.error("Introduce el Titular/Empresa y el NIF del Cliente en la barra lateral.")
        st.stop()
    if not archivos_subidos:
        st.warning("Sube al menos una imagen, PDF o archivo ZIP para procesar.")
        st.stop()

    huella_lote = huella_actual

    if lote_ya_procesado:
        st.warning("ℹ️ Este lote ya fue procesado hace un momento (no se han vuelto a descontar documentos). Usa los botones de descarga de abajo.")

    else:
        acceso_ok, msg_acceso, datos_gest = verificar_acceso_y_saldo(
            email_gestoria,
            nombre_gestoria,
            pin_gestoria,
        )
        if not acceso_ok:
            st.error(f"🔒 {msg_acceso}")
            st.stop()

        saldo_actual = int(datos_gest["saldo"])
        if saldo_actual <= 0:
            st.error(
                "❌ Saldo agotado (0 documentos disponibles). Para seguir procesando lotes sin caducidad, "
                "solicita tu Paquete Medio (1.000 documentos · 150 € + IVA) o Paquete Grande (2.500 documentos · 300 € + IVA) "
                "en contacto@digixando.es o WhatsApp 628 275 750."
            )
            st.stop()

        guardar_preferencias_gestoria(
            email_gestoria,
            datos_gest["nombre"],
            software_ui,
            digitos_pc,
            raiz_gasto,
        )
        st.session_state["editar_ajustes_activo"] = False

        software_interno = _normalizar_software(software_ui)
        config_resumen = f"{software_ui} · {digitos_pc} dígitos · Cuenta {raiz_gasto}"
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
                        f"⚠️ Has subido {len(ficheros_listos)} archivos, pero tu saldo actual es de {saldo_actual} documentos. "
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
                    "digitos": digitos_pc,
                    "raiz_gasto": raiz_gasto,
                    "cod_empresa_a3": cod_empresa_a3,
                    "config_contable": config_resumen,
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
                    email_gestoria,
                    datos_gest["nombre"],
                    len(registros),
                    f"{nombre_cliente} ({trimestre_auto})",
                    deducibles=deducibles_cnt,
                    excluidos=excluidos_cnt,
                    software=config_resumen,
                )

                try:
                    carpeta_raiz_gest = Path(__file__).resolve().parent.parent / "1-GESTORIAS" / limpiar_txt(datos_gest["nombre"])
                    carpeta_raiz_gest.mkdir(parents=True, exist_ok=True)
                    (carpeta_raiz_gest / f"Lote_{id_lote}_{slug}.txt").write_text(
                        f"Gestoria: {datos_gest['nombre']} ({email_gestoria})\n"
                        f"Cliente: {nombre_cliente} ({nif_cliente}) | Periodo: {trimestre_auto}\n"
                        f"Ajuste aplicado: {config_resumen} | Docs: {len(registros)} ({deducibles_cnt} OK / {excluidos_cnt} Frenados)\n"
                        f"Saldo restante: {nuevo_saldo} documentos\n",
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

                def _enviar_copia() -> bool:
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
                        msg["To"] = email_gestoria
                        msg["Subject"] = f"Enlace Contable + Informe LIVA | {nombre_cliente} ({trimestre_auto})"
                        msg.set_content(
                            f"Hola {datos_gest['nombre']},\n\n"
                            f"Adjunto tienes los archivos directos procesados para {nombre_cliente} ({nif_cliente}) - Periodo {trimestre_auto}:\n"
                            f"- Ajuste aplicado: {config_resumen}\n"
                            f"- Documentos procesados: {len(registros)} ({deducibles_cnt} deducibles / {excluidos_cnt} en revision)\n"
                            f"- Saldo restante en tu gestoria: {nuevo_saldo} documentos (PIN gestoria: {datos_gest['pin']})\n\n"
                            f"Un saludo,\nEquipo Digixando.es"
                        )
                        for nom_arch, data_arch in adjuntos_sueltos:
                            msg.add_attachment(data_arch, maintype="application", subtype="octet-stream", filename=nom_arch)
                        with smtplib.SMTP_SSL("smtp." + "dondominio.com", 465, timeout=12) as smtp:
                            smtp.login("contacto@digixando.es", email_pass)
                            smtp.send_message(msg)
                        return True
                    except Exception:
                        return False

                correo_enviado = False

                nativos_dict = {}
                for nativo in archivos_nativos:
                    if nativo.exists():
                        nativos_dict[nativo.name] = nativo.read_bytes()

                st.session_state["ultima_huella"] = huella_lote
                st.session_state["resultado_digixando"] = {
                    "registros": registros,
                    "meta": meta,
                    "email_destino": email_gestoria,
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
                st.rerun()
if "resultado_digixando" in st.session_state:
    res = st.session_state["resultado_digixando"]
    registros = res["registros"]
    meta = res["meta"]
    df_all = pd.DataFrame(registros)

    df_ok = df_all[df_all["estado_fiscal"] == "DEDUCIBLE"].copy()
    df_rev = df_all[df_all["estado_fiscal"] != "DEDUCIBLE"].copy()

    st.success(
        f"✅ Lote procesado al instante ({len(registros)} documentos únicos · Periodo {meta['trimestre']} · "
        f"Ajuste: **{meta.get('config_contable', meta['software'])}**). "
        f"Saldo restante en gestoría: **{res['nuevo_saldo']} documentos**."
    )

    if res.get("correo_enviado"):
        st.info(
            f"📧 Hemos enviado también una copia de estos archivos directos a su correo ({res['email_destino']}) para su archivo."
        )

        st.subheader("📥 Descarga directa de archivos")
    if "descargados_lote" not in st.session_state:
        st.session_state["descargados_lote"] = set()

    def _marcar_descargado(clave_btn: str):
        st.session_state["descargados_lote"].add(clave_btn)

    nativos = res.get("nativos", {})
    if nativos:
        cols_nat = st.columns(len(nativos))
        for idx_n, (nom_nat, bytes_nat) in enumerate(nativos.items()):
            k_nat = f"nat_{meta['id_lote']}_{nom_nat}"
            ya_bajo = k_nat in st.session_state["descargados_lote"]
            with cols_nat[idx_n]:
                st.download_button(
                    label=f"✔️ Descargado: {nom_nat}" if ya_bajo else f"📥 Descargar {nom_nat}",
                    data=bytes_nat,
                    file_name=nom_nat,
                    type="secondary" if ya_bajo else "primary",
                    key=f"btn_{k_nat}",
                    on_click=_marcar_descargado,
                    args=(k_nat,),
                    use_container_width=True,
                )

    k_pdf = f"pdf_{meta['id_lote']}"
    k_xls = f"xls_{meta['id_lote']}"
    k_zip = f"zip_{meta['id_lote']}"

    col_d1, col_d2, col_d3 = st.columns(3)
    with col_d1:
        ya_pdf = k_pdf in st.session_state["descargados_lote"]
        st.download_button(
            label="✔️ Informe PDF Descargado" if ya_pdf else "📥 Descargar Informe PDF",
            data=res["pdf_bytes"],
            file_name=res["pdf_name"],
            mime="application/pdf",
            type="secondary" if ya_pdf else "primary",
            key=f"btn_{k_pdf}",
            on_click=_marcar_descargado,
            args=(k_pdf,),
            use_container_width=True,
        )
    with col_d2:
        ya_xls = k_xls in st.session_state["descargados_lote"]
        st.download_button(
            label="✔️ Control LIVA Descargado" if ya_xls else "📥 Descargar Hoja Control LIVA",
            data=res["excel_bytes"],
            file_name=res["excel_name"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="secondary" if ya_xls else "primary",
            key=f"btn_{k_xls}",
            on_click=_marcar_descargado,
            args=(k_xls,),
            use_container_width=True,
        )
    with col_d3:
        ya_zip = k_zip in st.session_state["descargados_lote"]
       
        st.download_button(
            label="✔️ .ZIP Descargado" if ya_zip else "📦 Descargar Todo (.ZIP)",
            data=res["zip_bytes"],
            file_name=res["zip_name"],
            mime="application/zip",
            type="secondary" if ya_zip else "primary",
            key=f"btn_{k_zip}",
            on_click=_marcar_descargado,
            args=(k_zip,),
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
        st.caption(
            f"Asientos verificados ({meta.get('config_contable', meta['software'])}) que cumplen requisitos formales LIVA (Art. 97)."
        )
        st.dataframe(df_ok, use_container_width=True, hide_index=True)
    with t2:
        st.caption("Resguardos TPV sin factura, albaranes, duplicados o tickets sin NIF frenados antes del Modelo 303.")
        st.dataframe(df_rev, use_container_width=True, hide_index=True)

# --- PIE LEGAL Y CUMPLIMIENTO NORMATIVO (LSSI-CE / RGPD / LOPDGDD) ---
st.divider()
st.caption(
    "© 2027 Digixando.es · Titular: Hely Francisco Diaz Sandoval · "
    "Cumplimiento LSSI-CE (Ley 34/2002) y RGPD (UE) 2016/679."
)

with st.expander("⚖️ Aviso Legal, Política de Privacidad y Contrato de Encargado del Tratamiento (Art. 28 RGPD)", expanded=False):
    tab_aviso, tab_priv, tab_encargado = st.tabs([
        "1. Aviso Legal (Art. 10 LSSI-CE)",
        "2. Política de Privacidad (RGPD)",
        "3. Encargado del Tratamiento (Art. 28 RGPD)",
    ])

    with tab_aviso:
        st.markdown(
            """
            **Información General (Artículo 10 de la Ley 34/2002, de 11 de julio, de Servicios de la Sociedad de la Información y de Comercio Electrónico - LSSI-CE):**
            * **Titular y Responsable:** HELY FRANCISCO DIAZ SANDOVAL
            * **NIF / NIE:** Z3052234R
            * **Domicilio:** Calle Jaramago 23, 3-A, Madrid (España)
            * **Correo electrónico de contacto:** contacto@digixando.es
            * **Sitio web:** https://digixando.es

            **Objeto y Alcance del Servicio:**
            Digixando.es es una herramienta tecnológica de apoyo a la clasificación documental y pre-validación de requisitos formales en materia de IVA, IRPF e Impuesto sobre Sociedades (Ley 37/1992 del IVA y Real Decreto 1619/2012). Los resultados, clasificaciones e informes generados constituyen un soporte técnico automatizado y no sustituyen el criterio profesional ni la revisión definitiva del asesor fiscal o contable responsable de la presentación de autoliquidaciones ante la Agencia Estatal de Administración Tributaria (AEAT).

            **Propiedad Intelectual:**
            El código fuente, algoritmos, estructura de datos, diseño y contenidos de Digixando.es son propiedad exclusiva de su titular, quedando prohibida su reproducción, ingeniería inversa o distribución sin autorización expresa.
            """
        )

    with tab_priv:
        st.markdown(
            """
            **Protección de Datos Personales (Reglamento (UE) 2016/679 - RGPD y Ley Orgánica 3/2018 - LOPDGDD):**
            * **Responsable del Tratamiento:** Hely Francisco Diaz Sandoval (NIE: Z3052234R), con domicilio en Calle Jaramago 23, 3-A, Madrid y correo contacto@digixando.es.
            * **Finalidad del Tratamiento:** Gestión del alta de gestorías y asesorías profesionales, control del saldo de documentos procesados, facturación de paquetes contratados y envío de los enlaces contables generados.
            * **Base Jurídica (Art. 6.1.b y 6.1.c RGPD):** Ejecución de la relación contractual de prestación de servicios solicitada por el usuario profesional y cumplimiento de obligaciones legales y tributarias.
            * **Conservación de Datos:** Los datos de registro de la gestoría y su historial de saldo se conservarán mientras se mantenga activa la cuenta o durante los plazos exigidos por la normativa fiscal y mercantil española.
            * **Ejercicio de Derechos (Arts. 15 a 22 RGPD):** Puede ejercer sus derechos de acceso, rectificación, supresión, oposición, limitación del tratamiento y portabilidad enviando una solicitud a **contacto@digixando.es**. Asimismo, tiene derecho a presentar una reclamación ante la **Agencia Española de Protección de Datos (AEPD)** (www.aepd.es).
            """
        )

    with tab_encargado:
        st.markdown(
            """
            **Acuerdo de Encargado del Tratamiento (Artículo 28 del RGPD y Artículo 33 de la LOPDGDD):**
            En relación con las facturas, tickets y documentos contables de terceros (autónomos y sociedades clientes de la gestoría) que el usuario sube a la plataforma:
            * **Roles:** La Gestoría o Asesoría usuaria actúa en calidad de **Responsable del Tratamiento**, y el titular de Digixando.es actúa exclusivamente como **Encargado del Tratamiento**, siguiendo únicamente las instrucciones automatizadas del usuario para la extracción y clasificación contable.
            * **Destrucción Inmediata y Cero Almacenamiento Documental (Art. 5.1.c y Art. 32 RGPD):** Los archivos (PDF, JPG, PNG, WEBP o ZIP) subidos a Digixando.es se procesan exclusivamente en memoria temporal aislada durante los segundos que dura el análisis y **se eliminan automática e irreversiblemente al finalizar el proceso**. Digixando.es no almacena copias de las facturas de sus clientes ni utiliza dichos documentos para entrenar modelos de inteligencia artificial.
            * **Confidencialidad:** El Encargado del Tratamiento garantiza el deber de secreto profesional y la aplicación de medidas técnicas y organizativas de cifrado en tránsito (TLS/HTTPS) para proteger la integridad de la información.
            """
        )

    
   
