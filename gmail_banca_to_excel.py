"""
Lee correos de Gmail cuyo asunto sea "NOTIFICACION BANCA POR INTERNET",
extrae los campos Fecha, Evento, Cuenta Origen e Importe, y los vuelca
a una nueva hoja del archivo prueba.xlsx.

Setup (una sola vez):
  - credentials.json descargado de Google Cloud Console (OAuth Desktop client)
  - Guardado en: C:\\Users\\Marco\\Documents\\credentials.json
  - La primera ejecucion abre una ventana del navegador para autorizar.
    Despues guarda token.json y no vuelve a pedir permiso.
"""
import base64
import os
import re
import sys
from datetime import datetime
from email import message_from_bytes
from html import unescape
from pathlib import Path

from bs4 import BeautifulSoup
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

# ----- Config -----
DOCUMENTS   = Path(r"C:\Users\Marco\Documents")
CREDENTIALS = DOCUMENTS / "credentials.json"
TOKEN_FILE  = DOCUMENTS / "token.json"
EXCEL_FILE  = DOCUMENTS / "prueba.xlsx"
SHEET_NAME  = "NotificacionesBanca"
SUBJECT     = "NOTIFICACION BANCA POR INTERNET"
SCOPES      = ["https://www.googleapis.com/auth/gmail.readonly"]


def authenticate():
    """Devuelve credenciales validas, refrescando o pidiendo login si toca."""
    creds = None
    if TOKEN_FILE.exists():
        creds = Credentials.from_authorized_user_file(str(TOKEN_FILE), SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file(str(CREDENTIALS), SCOPES)
            creds = flow.run_local_server(port=0)
        TOKEN_FILE.write_text(creds.to_json(), encoding="utf-8")
    return creds


def get_body_html(payload):
    """Camina el arbol MIME y devuelve el HTML del cuerpo (o texto plano si no hay HTML)."""
    def walk(part):
        mime_type = part.get("mimeType", "")
        body = part.get("body", {})
        data = body.get("data")

        if mime_type == "text/html" and data:
            return base64.urlsafe_b64decode(data).decode("utf-8", errors="replace")
        if "parts" in part:
            for sub in part["parts"]:
                html = walk(sub)
                if html:
                    return html
        return ""

    html = walk(payload)
    if html:
        return html

    # Fallback: si no hubo HTML, busca text/plain
    def walk_plain(part):
        mime_type = part.get("mimeType", "")
        body = part.get("body", {})
        data = body.get("data")
        if mime_type == "text/plain" and data:
            return base64.urlsafe_b64decode(data).decode("utf-8", errors="replace")
        if "parts" in part:
            for sub in part["parts"]:
                txt = walk_plain(sub)
                if txt:
                    return txt
        return ""
    return walk_plain(payload)


def extract_fields_from_html(html):
    """
    Los correos de Banco Union vienen en una tabla HTML con estructura:
        <tr><td><strong>Etiqueta:</strong></td><td>Valor</td></tr>
    Parseamos celda por celda y devolvemos un dict {etiqueta_limpia: valor}.
    """
    soup = BeautifulSoup(html, "html.parser")
    pairs = {}
    for tr in soup.find_all("tr"):
        cells = tr.find_all("td")
        if len(cells) != 2:
            continue
        label = cells[0].get_text(" ", strip=True).rstrip(":").strip()
        value = cells[1].get_text(" ", strip=True).strip()
        if label and value:
            pairs[label.lower()] = value
    return pairs


def get_field(pairs, *aliases):
    """Devuelve el primer valor que coincida con alguna de las etiquetas dadas."""
    for alias in aliases:
        v = pairs.get(alias.lower())
        if v:
            return v
    return ""


def parse_email_date(internal_date_ms, headers):
    """Devuelve string legible de la fecha del mensaje."""
    # Primero intenta header Date
    for h in headers:
        if h.get("name", "").lower() == "date":
            return h.get("value", "")
    # Fallback: internalDate (epoch ms)
    if internal_date_ms:
        return datetime.fromtimestamp(int(internal_date_ms) / 1000).strftime(
            "%Y-%m-%d %H:%M:%S"
        )
    return ""


def main():
    print(">>> Autenticando con Gmail...")
    creds = authenticate()
    service = build("gmail", "v1", credentials=creds)

    print(f">>> Buscando correos con asunto: '{SUBJECT}'")
    query = f'subject:"{SUBJECT}"'

    # Pagina y junta todos los mensajes
    messages = []
    page_token = None
    while True:
        resp = service.users().messages().list(
            userId="me", q=query, pageToken=page_token, maxResults=500
        ).execute()
        messages.extend(resp.get("messages", []))
        page_token = resp.get("nextPageToken")
        if not page_token:
            break

    print(f">>> Encontrados {len(messages)} correos.")

    if not messages:
        print("    No hay correos que coincidan con ese asunto. Salgo sin tocar el Excel.")
        return 0

    rows = []
    for i, msg_ref in enumerate(messages, 1):
        msg = service.users().messages().get(
            userId="me", id=msg_ref["id"], format="full"
        ).execute()

        payload = msg.get("payload", {})
        headers = payload.get("headers", [])
        fecha_correo = parse_email_date(msg.get("internalDate"), headers)
        html = get_body_html(payload)
        pairs = extract_fields_from_html(html)

        fecha   = get_field(pairs, "Fecha")
        hora    = get_field(pairs, "Hora")
        evento  = get_field(pairs, "Evento")
        cuenta  = get_field(pairs, "Nro. Cuenta Origen", "Cuenta Origen", "Nro Cuenta Origen")
        importe = get_field(pairs, "Por un importe de", "Importe")
        moneda  = get_field(pairs, "Moneda")

        rows.append({
            "FechaCorreo": fecha_correo,
            "Fecha":       fecha,
            "Hora":        hora,
            "Evento":      evento,
            "CuentaOrigen": cuenta,
            "Importe":     importe,
            "Moneda":      moneda,
        })
        print(f"    [{i}/{len(messages)}] OK - {fecha} {hora} | {evento[:40]} | {importe} {moneda}")

    # ----- Escribir en Excel -----
    print(f">>> Abriendo {EXCEL_FILE}")
    book = load_workbook(EXCEL_FILE)

    # Si ya existe la hoja, la reemplazamos
    if SHEET_NAME in book.sheetnames:
        del book[SHEET_NAME]
    sheet = book.create_sheet(SHEET_NAME)

    # Encabezados
    headers_row = ["FechaCorreo", "Fecha", "Hora", "Evento", "Cuenta Origen", "Importe", "Moneda"]
    sheet.append(headers_row)

    # Estilo del header
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="305496")
    for col_idx in range(1, len(headers_row) + 1):
        cell = sheet.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Datos
    for r in rows:
        sheet.append([
            r["FechaCorreo"],
            r["Fecha"],
            r["Hora"],
            r["Evento"],
            r["CuentaOrigen"],
            r["Importe"],
            r["Moneda"],
        ])

    # Ancho de columnas autoaproximado
    for col_idx, key in enumerate(
        ["FechaCorreo", "Fecha", "Hora", "Evento", "CuentaOrigen", "Importe", "Moneda"], 1
    ):
        max_len = max(
            [len(str(r[key])) for r in rows] + [len(headers_row[col_idx - 1])]
        )
        sheet.column_dimensions[sheet.cell(row=1, column=col_idx).column_letter].width = min(
            max_len + 2, 60
        )

    book.save(EXCEL_FILE)
    print(f">>> Listo. Hoja '{SHEET_NAME}' actualizada con {len(rows)} filas.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
