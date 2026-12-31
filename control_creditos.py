import io
import sqlite3
import random
import shutil
import sys
import smtplib
from email.message import EmailMessage
from datetime import datetime
from pathlib import Path
import pandas as pd

CARPETA_ACTUAL = Path(__file__).resolve().parent
ARCHIVO_DB = CARPETA_ACTUAL / "digixando.db"
ARCHIVO_HTML = CARPETA_ACTUAL / "PANEL_CONTABILIDAD.html"
CARPETA_BACKUP = CARPETA_ACTUAL / "_RESPALDO_CONTABILIDAD"

def _conectar() -> sqlite3.Connection:
    conn = sqlite3.connect(ARCHIVO_DB, timeout=30.0)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL;")
    return conn

def inicializar_db():
    with _conectar() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS gestorias (
                email TEXT PRIMARY KEY,
                nombre TEXT NOT NULL,
                pin TEXT NOT NULL,
                fecha_alta TEXT NOT NULL,
                comprados INTEGER NOT NULL DEFAULT 50,
                consumidos INTEGER NOT NULL DEFAULT 0,
                saldo INTEGER NOT NULL DEFAULT 50,
                ultima_actividad TEXT NOT NULL,
                software_pref TEXT NOT NULL DEFAULT 'ContaSOL',
                digitos_pref INTEGER NOT NULL DEFAULT 8,
                raiz_gasto_pref TEXT NOT NULL DEFAULT '629'
            )
        """)
        cols_existentes = {row["name"] for row in conn.execute("PRAGMA table_info(gestorias)").fetchall()}
        if "software_pref" not in cols_existentes:
            conn.execute("ALTER TABLE gestorias ADD COLUMN software_pref TEXT NOT NULL DEFAULT 'ContaSOL'")
        if "digitos_pref" not in cols_existentes:
            conn.execute("ALTER TABLE gestorias ADD COLUMN digitos_pref INTEGER NOT NULL DEFAULT 8")
        if "raiz_gasto_pref" not in cols_existentes:
            conn.execute("ALTER TABLE gestorias ADD COLUMN raiz_gasto_pref TEXT NOT NULL DEFAULT '629'")

        conn.execute("""
            CREATE TABLE IF NOT EXISTS historial (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                fecha TEXT NOT NULL,
                email_gestoria TEXT NOT NULL,
                gestoria TEXT NOT NULL,
                tipo TEXT NOT NULL,
                creditos TEXT NOT NULL,
                importe TEXT NOT NULL,
                detalle TEXT NOT NULL
            )
        """)

def _enviar_alerta_admin(asunto: str, cuerpo: str):
    try:
        import streamlit as st
        email_pass = str(st.secrets["EMAIL_PASS"]).strip()
        if not email_pass:
            return
        msg = EmailMessage()
        msg["From"] = "contacto@digixando.es"
        msg["To"] = "contacto@digixando.es"
        msg["Subject"] = f"[DIGIXANDO ALERTA] {asunto}"
        msg.set_content(cuerpo)
        with smtplib.SMTP_SSL("smtp." + "dondominio.com", 465, timeout=8) as smtp:
            smtp.login("contacto@digixando.es", email_pass)
            smtp.send_message(msg)
    except Exception:
        pass

def enviar_confirmacion_recarga_gestoria(email_destino: str, nombre_gest: str, creditos_sumados: int, nuevo_saldo: int, pin: str, paquete: str) -> bool:
    try:
        import streamlit as st
        email_pass = str(st.secrets["EMAIL_PASS"]).strip()
        if not email_pass:
            return False
        msg = EmailMessage()
        msg["From"] = "Digixando.es <contacto@digixando.es>"
        msg["To"] = email_destino
        msg["Subject"] = f"Confirmacion de Recarga (+{creditos_sumados} docs) y PIN de Seguridad | Digixando.es"
        msg.set_content(
            f"Hola {nombre_gest},\n\n"
            f"Confirmamos la activacion de tu recarga en Digixando.es:\n"
            f"- Paquete activado: {paquete} (+{creditos_sumados} documentos sin caducidad)\n"
            f"- Saldo total disponible: {nuevo_saldo} documentos\n"
            f"- Tu PIN personal de seguridad (4 digitos): {pin}\n\n"
            f"Introduce este PIN junto a tu correo cada vez que proceses un lote.\n\n"
            f"Un saludo,\nEquipo Digixando.es"
        )
        with smtplib.SMTP_SSL("smtp." + "dondominio.com", 465, timeout=10) as smtp:
            smtp.login("contacto@digixando.es", email_pass)
            smtp.send_message(msg)
        return True
    except Exception:
        return False

def _respaldar_y_actualizar_panel():
    CARPETA_BACKUP.mkdir(exist_ok=True)
    hoy = datetime.now().strftime("%Y-%m-%d")
    if ARCHIVO_DB.exists():
        shutil.copy2(ARCHIVO_DB, CARPETA_BACKUP / f"backup_digixando_{hoy}.db")
    generar_panel_html()

def asegurar_gestoria(email: str, nombre: str) -> dict:
    inicializar_db()
    clave = email.strip().lower()
    nombre_limpio = (nombre or clave).strip()
    ahora = datetime.now().strftime("%d/%m/%Y %H:%M")

    es_nueva = False
    with _conectar() as conn:
        fila = conn.execute("SELECT * FROM gestorias WHERE email = ?", (clave,)).fetchone()
        if fila is None:
            es_nueva = True
            pin_nuevo = f"{random.randint(1000, 9999)}"
            conn.execute(
                """
                INSERT INTO gestorias (
                    email, nombre, pin, fecha_alta, comprados, consumidos, saldo, ultima_actividad,
                    software_pref, digitos_pref, raiz_gasto_pref
                )
                VALUES (?, ?, ?, ?, 50, 0, 50, ?, 'ContaSOL', 8, '629')
                """,
                (clave, nombre_limpio, pin_nuevo, ahora, ahora),
            )
            conn.execute(
                """
                INSERT INTO historial (fecha, email_gestoria, gestoria, tipo, creditos, importe, detalle)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    ahora,
                    clave,
                    nombre_limpio,
                    "Paquete Inicial Cortesía (0 €)",
                    "+50",
                    "0,00 €",
                    f"Alta cortesía 50 documentos iniciales | PIN asignado: {pin_nuevo}",
                ),
            )
            fila = conn.execute("SELECT * FROM gestorias WHERE email = ?", (clave,)).fetchone()

    _respaldar_y_actualizar_panel()
    datos = dict(fila)

    if es_nueva:
        _enviar_alerta_admin(
            f"Nueva gestoría registrada: {datos['nombre']}",
            f"Se ha dado de alta una nueva gestoría con 50 documentos iniciales de cortesía:\n\n"
            f"- Gestoría: {datos['nombre']}\n"
            f"- Email: {datos['email']}\n"
            f"- PIN asignado: {datos['pin']}\n"
            f"- Fecha: {ahora}\n",
        )
    return datos
def obtener_preferencias_gestoria(email: str) -> dict:
    inicializar_db()
    clave = email.strip().lower()
    if not clave or "@" not in clave:
        return {
            "existe": False,
            "software_pref": "ContaSOL",
            "digitos_pref": 8,
            "raiz_gasto_pref": "629",
        }
    with _conectar() as conn:
        fila = conn.execute(
            "SELECT software_pref, digitos_pref, raiz_gasto_pref, consumidos FROM gestorias WHERE email = ?",
            (clave,),
        ).fetchone()
    if fila:
        return {
            "existe": int(fila["consumidos"] or 0) > 0,
            "software_pref": fila["software_pref"] or "ContaSOL",
            "digitos_pref": int(fila["digitos_pref"] or 8),
            "raiz_gasto_pref": fila["raiz_gasto_pref"] or "629",
        }
    return {
        "existe": False,
        "software_pref": "ContaSOL",
        "digitos_pref": 8,
        "raiz_gasto_pref": "629",
    }

def guardar_preferencias_gestoria(email: str, nombre: str, software_pref: str, digitos_pref: int, raiz_gasto_pref: str):
    datos = asegurar_gestoria(email, nombre)
    with _conectar() as conn:
        conn.execute(
            """
            UPDATE gestorias
            SET software_pref = ?,
                digitos_pref = ?,
                raiz_gasto_pref = ?
            WHERE email = ?
            """,
            (software_pref, int(digitos_pref), raiz_gasto_pref, datos["email"]),
        )

def verificar_acceso_y_saldo(email: str, nombre: str, pin_ingresado: str = "") -> tuple[bool, str, dict]:
    datos = asegurar_gestoria(email, nombre)
    requiere_pin = datos["comprados"] > 50

    if requiere_pin and pin_ingresado.strip() != datos["pin"]:
        return (
            False,
            "Esta cuenta tiene saldo recargado protegido. Introduce tu PIN de 4 dígitos para continuar.",
            datos,
        )
    return True, "OK", datos

def consultar_saldo(email: str, nombre: str) -> int:
    datos = asegurar_gestoria(email, nombre)
    return int(datos["saldo"])

def descontar_creditos(
    email: str,
    nombre: str,
    cantidad: int,
    detalle_lote: str,
    deducibles: int = 0,
    excluidos: int = 0,
    software: str = "ContaSOL",
) -> int:
    datos = asegurar_gestoria(email, nombre)
    ahora = datetime.now().strftime("%d/%m/%Y %H:%M")

    resumen_auditoria = (
        f"{detalle_lote} | Total: {cantidad} docs ({deducibles} OK / {excluidos} Frenados) | Ajuste: {software}"
    )

    with _conectar() as conn:
        conn.execute(
            """
            UPDATE gestorias
            SET consumidos = consumidos + ?,
                saldo = saldo - ?,
                ultima_actividad = ?
            WHERE email = ?
            """,
            (cantidad, cantidad, ahora, datos["email"]),
        )
        conn.execute(
            """
            INSERT INTO historial (fecha, email_gestoria, gestoria, tipo, creditos, importe, detalle)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (ahora, datos["email"], datos["nombre"], "Consumo Lote", f"-{cantidad}", "-", resumen_auditoria),
        )
        fila = conn.execute("SELECT * FROM gestorias WHERE email = ?", (datos["email"],)).fetchone()

    _respaldar_y_actualizar_panel()
    nuevo_saldo = int(fila["saldo"])

    if nuevo_saldo < 50:
        _enviar_alerta_admin(
            f"SALDO BAJO ({nuevo_saldo} disp.): {datos['nombre']}",
            f"La gestoría {datos['nombre']} ({datos['email']}) acaba de procesar un lote y tiene saldo bajo:\n\n"
            f"- Saldo restante: {nuevo_saldo} documentos\n"
            f"- Último lote: {resumen_auditoria}\n"
            f"- PIN de la gestoría: {datos['pin']}\n\n"
            f"Es buen momento para contactarles y ofrecer recarga (150 € o 300 €).",
        )

    return nuevo_saldo

def registrar_pago(email: str, creditos_sumar: int, importe_str: str, concepto: str) -> dict:
    datos = asegurar_gestoria(email, email)
    ahora = datetime.now().strftime("%d/%m/%Y %H:%M")

    with _conectar() as conn:
        conn.execute(
            """
            UPDATE gestorias
            SET comprados = comprados + ?,
                saldo = saldo + ?,
                ultima_actividad = ?
            WHERE email = ?
            """,
            (creditos_sumar, creditos_sumar, ahora, datos["email"]),
        )
        conn.execute(
            """
            INSERT INTO historial (fecha, email_gestoria, gestoria, tipo, creditos, importe, detalle)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                ahora,
                datos["email"],
                datos["nombre"],
                concepto,
                f"+{creditos_sumar}",
                importe_str,
                f"Recarga confirmada (Sin caducidad) | PIN activo: {datos['pin']}",
            ),
        )
        fila = conn.execute("SELECT * FROM gestorias WHERE email = ?", (datos["email"],)).fetchone()

    _respaldar_y_actualizar_panel()
    return dict(fila)

def exportar_contabilidad_excel_bytes() -> bytes:
    inicializar_db()
    with _conectar() as conn:
        df_gest = pd.read_sql_query("SELECT * FROM gestorias ORDER BY ultima_actividad DESC", conn)
        df_hist = pd.read_sql_query("SELECT * FROM historial ORDER BY id DESC", conn)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_gest.to_excel(writer, sheet_name="01_GESTORIAS_SALDOS", index=False)
        df_hist.to_excel(writer, sheet_name="02_HISTORIAL_MOVIMIENTOS", index=False)
    return buf.getvalue()

def generar_panel_html():
    inicializar_db()
    with _conectar() as conn:
        gestorias = conn.execute("SELECT * FROM gestorias ORDER BY ultima_actividad DESC").fetchall()
        historial = conn.execute("SELECT * FROM historial ORDER BY id DESC LIMIT 250").fetchall()

    filas_resumen = []
    for g in gestorias:
        s = g["saldo"]
        if s <= 0:
            estado = "<span style='background:#FEE2E2;color:#991B1B;padding:4px 8px;border-radius:6px;font-weight:bold;'>SIN SALDO</span>"
        elif s < 50:
            estado = "<span style='background:#FEF3C7;color:#92400E;padding:4px 8px;border-radius:6px;font-weight:bold;'>SALDO BAJO (&lt;50)</span>"
        else:
            estado = "<span style='background:#DCFCE7;color:#166534;padding:4px 8px;border-radius:6px;font-weight:bold;'>OK</span>"
        filas_resumen.append(
            f"<tr><td><strong>{g['nombre']}</strong></td><td>{g['email']}</td>"
            f"<td style='text-align:center;font-family:monospace;font-weight:bold;color:#1D4ED8;'>{g['pin']}</td>"
            f"<td>{g['fecha_alta']}</td><td style='text-align:center;'>{g['comprados']}</td>"
            f"<td style='text-align:center;'>{g['consumidos']}</td>"
            f"<td style='text-align:center;font-size:1.1em;'><strong>{s}</strong></td>"
            f"<td style='text-align:center;'>{estado}</td><td>{g['ultima_actividad']}</td></tr>"
        )

    filas_hist = []
    for h in historial:
        color_cred = "#166534" if str(h["creditos"]).startswith("+") else "#991B1B"
        filas_hist.append(
            f"<tr><td>{h['fecha']}</td><td><strong>{h['gestoria']}</strong></td><td>{h['tipo']}</td>"
            f"<td style='text-align:center;color:{color_cred};font-weight:bold;'>{h['creditos']}</td>"
            f"<td style='text-align:right;'>{h['importe']}</td><td>{h['detalle']}</td></tr>"
        )

    txt_resumen = "".join(filas_resumen) or "<tr><td colspan='9' style='text-align:center;'>Sin gestorias registradas aun.</td></tr>"
    txt_hist = "".join(filas_hist) or "<tr><td colspan='6' style='text-align:center;'>Sin movimientos aun.</td></tr>"
    fecha_now = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    partes = [
        "<!DOCTYPE html><html lang='es'><head><meta charset='UTF-8'><title>Contabilidad Digixando.es</title>",
        "<style>body{font-family:Segoe UI,sans-serif;background:#F8FAFC;color:#0F172A;padding:24px;max-width:1280px;margin:auto;}",
        "h1{color:#0F2342;margin-bottom:4px;}h2{color:#1E293B;margin-top:32px;border-bottom:2px solid #CBD5E1;padding-bottom:6px;}",
        "table{width:100%;border-collapse:collapse;background:#fff;box-shadow:0 2px 8px rgba(0,0,0,0.06);border-radius:8px;overflow:hidden;margin-top:12px;}",
        "th{background:#0F2342;color:#fff;padding:12px;text-align:left;font-size:0.85rem;}",
        "td{padding:10px 12px;border-bottom:1px solid #E2E8F0;font-size:0.9rem;}tr:hover{background:#F1F5F9;}</style></head><body>",
        "<h1>Panel de Contabilidad y Auditoria - digixando.es</h1>",
        f"<p style='color:#475569;'>Base de datos SQLite concurrente | Actualizado: {fecha_now}</p>",
        "<h2>1. Resumen de Gestorias, PIN y Saldos Disponibles</h2><table><thead><tr>",
        "<th>Gestoria</th><th>Email</th><th>PIN</th><th>Fecha Alta</th><th>Comprados</th><th>Consumidos</th><th>Saldo Actual</th><th>Estado</th><th>Ultima Actividad</th>",
        f"</tr></thead><tbody>{txt_resumen}</tbody></table>",
        "<h2>2. Historial de Auditoria, Pagos y Lotes Procesados</h2><table><thead><tr>",
        "<th>Fecha y Hora</th><th>Gestoria</th><th>Movimiento</th><th>Creditos</th><th>Importe</th><th>Detalle de Auditoria</th>",
        f"</tr></thead><tbody>{txt_hist}</tbody></table></body></html>",
    ]
    ARCHIVO_HTML.write_text("\n".join(partes), encoding="utf-8")

if __name__ == "__main__":
    inicializar_db()
    generar_panel_html()
    if "--solo-panel" in sys.argv:
        sys.exit(0)
