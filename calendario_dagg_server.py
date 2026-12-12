import datetime
import json
import os
import sys
import threading
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
import openpyxl

BASE_DIR = Path(__file__).resolve().parent
EXCEL_PATH = BASE_DIR / "Pianificatore_Settimanale_e_Lista_Spesa.xlsx"
HTML_PATH = BASE_DIR / "calendario_dagg.html"
PORT = 8080

excel_lock = threading.Lock()


def _to_iso_date(val):
    if isinstance(val, datetime.datetime):
        return val.date().isoformat()
    if isinstance(val, datetime.date):
        return val.isoformat()
    if isinstance(val, str) and val.strip():
        s = val.strip()
        for fmt in ("%Y-%m-%d", "%d/%m/%Y"):
            try:
                return datetime.datetime.strptime(s, fmt).date().isoformat()
            except ValueError:
                pass
    return ""


def _to_hhmm(val):
    if isinstance(val, datetime.time):
        return val.strftime("%H:%M")
    if isinstance(val, datetime.datetime):
        return val.strftime("%H:%M")
    if isinstance(val, str) and val.strip():
        return val.strip()[:5]
    return "09:00"


def read_excel_data():
    with excel_lock:
        wb = openpyxl.load_workbook(EXCEL_PATH, data_only=False)
        ws_cal = wb["Calendario Settimanale"]
        ws_persone = wb["Lista Persone"]
        ws_liste = wb["Liste"]

        people = []
        for r in range(3, 53):
            v = ws_persone.cell(row=r, column=1).value
            if v is not None and str(v).strip():
                people.append(str(v).strip())

        types = []
        for r in range(2, 20):
            v = ws_liste.cell(row=r, column=1).value
            if v is not None and str(v).strip():
                types.append(str(v).strip())

        events = []
        for r in range(4, ws_cal.max_row + 1):
            dt_val = ws_cal.cell(row=r, column=1).value
            iso_date = _to_iso_date(dt_val)
            if not iso_date:
                continue
            tm_val = ws_cal.cell(row=r, column=5).value
            typ_val = ws_cal.cell(row=r, column=6).value or "Altro"
            title_val = ws_cal.cell(row=r, column=7).value or ""
            owner_val = ws_cal.cell(row=r, column=8).value or ""
            manual_st = ws_cal.cell(row=r, column=9).value or ""
            note_val = ws_cal.cell(row=r, column=11).value or ""

            events.append({
                "row": r,
                "date": iso_date,
                "time": _to_hhmm(tm_val),
                "type": str(typ_val).strip(),
                "title": str(title_val).strip(),
                "owner": str(owner_val).strip(),
                "manualStatus": str(manual_st).strip(),
                "note": str(note_val).strip(),
            })

        wb.close()
        return {"people": people, "types": types, "events": events}


def add_excel_event(payload):
    with excel_lock:
        wb = openpyxl.load_workbook(EXCEL_PATH)
        ws_cal = wb["Calendario Settimanale"]

        target_row = None
        for r in range(4, 104):
            if ws_cal.cell(row=r, column=1).value in (None, ""):
                target_row = r
                break

        if target_row is None:
            wb.close()
            raise ValueError("Tabella Calendario Settimanale piena (max 100 righe).")

        dt = datetime.datetime.strptime(payload["date"], "%Y-%m-%d").date()
        tm_parts = (payload.get("time") or "09:00").split(":")
        tm = datetime.time(int(tm_parts[0]), int(tm_parts[1]))

        ws_cal.cell(row=target_row, column=1, value=dt)
        ws_cal.cell(row=target_row, column=5, value=tm)
        ws_cal.cell(row=target_row, column=6, value=payload.get("type", "Altro"))
        ws_cal.cell(row=target_row, column=7, value=payload.get("title", ""))
        ws_cal.cell(row=target_row, column=8, value=payload.get("owner", ""))
        manual_st = payload.get("manualStatus", "")
        ws_cal.cell(row=target_row, column=9, value=manual_st if manual_st else None)
        ws_cal.cell(row=target_row, column=11, value=payload.get("note", ""))

        wb.save(EXCEL_PATH)
        wb.close()
        return target_row


def update_excel_event(payload):
    with excel_lock:
        wb = openpyxl.load_workbook(EXCEL_PATH)
        ws_cal = wb["Calendario Settimanale"]
        r = int(payload["row"])
        if r < 4 or r > 103:
            wb.close()
            raise ValueError("Riga non valida.")

        if "owner" in payload:
            ws_cal.cell(row=r, column=8, value=payload["owner"] or None)
        if "manualStatus" in payload:
            ms = payload["manualStatus"]
            ws_cal.cell(row=r, column=9, value=ms if ms else None)
        if "note" in payload:
            ws_cal.cell(row=r, column=11, value=payload["note"])

        wb.save(EXCEL_PATH)
        wb.close()


class CalendarioHandler(BaseHTTPRequestHandler):
    def _send_json(self, status, data):
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _read_json(self):
        length = int(self.headers.get("Content-Length", 0))
        raw = self.rfile.read(length) if length > 0 else b"{}"
        return json.loads(raw.decode("utf-8"))

    def do_GET(self):
        if self.path in ("/", "/index.html"):
            if not HTML_PATH.exists():
                self.send_error(404, "calendario_dagg.html non trovato")
                return
            data = HTML_PATH.read_bytes()
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)
        elif self.path == "/api/data":
            try:
                self._send_json(200, read_excel_data())
            except Exception as exc:
                self._send_json(500, {"error": str(exc)})
        else:
            self.send_error(404)

    def do_POST(self):
        try:
            payload = self._read_json()
            if self.path == "/api/events":
                row = add_excel_event(payload)
                self._send_json(200, {"ok": True, "row": row})
            elif self.path == "/api/events/update":
                update_excel_event(payload)
                self._send_json(200, {"ok": True})
            else:
                self.send_error(404)
        except PermissionError:
            self._send_json(409, {"error": "Il file Excel è aperto in un altro programma. Chiudilo prima di salvare."})
        except Exception as exc:
            self._send_json(500, {"error": str(exc)})

    def log_message(self, format, *args):
        pass


def main():
    port = int(os.environ.get("PORT", PORT))
    host = os.environ.get("HOST", "0.0.0.0")
    server = ThreadingHTTPServer((host, port), CalendarioHandler)
    url = f"http://127.0.0.1:{port}"
    print(f"Calendario DAGG attivo su {url} (bind {host}:{port})")
    print(f"File Excel collegato: {EXCEL_PATH}")
    print("Premi Ctrl+C per chiudere il server.")
    if "--no-browser" not in sys.argv and "PORT" not in os.environ:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nServer chiuso.")
        server.server_close()


if __name__ == "__main__":
    main()
