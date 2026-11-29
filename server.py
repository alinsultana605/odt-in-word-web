#!/usr/bin/env python3
"""Atelier local pentru PDF, documente Office și imagini."""

import argparse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
from threading import BoundedSemaphore, Timer
from urllib.parse import parse_qs, urlsplit
import webbrowser

from conversii import CONVERSII, PAGINI_IN_SLIDE_URI, TIPURI, DocumentInvalid, converteste_fisier
from odt_in_word import gaseste_libreoffice


HOST = "127.0.0.1"
LIMITA = 50 * 1024 * 1024
LIMITA_LOT = 150 * 1024 * 1024
RUNTIME = Path.home() / ".cache/codex-runtimes/codex-primary-runtime/dependencies"
FORMATE_OFFICE = {
    extensie: {tinta: {"pagini": filtru == PAGINI_IN_SLIDE_URI} for tinta, filtru in optiuni.items()}
    for extensie, optiuni in CONVERSII.items()
}


def gaseste_poppler():
    for cale in ("pdftoppm", "/opt/homebrew/bin/pdftoppm", "/usr/local/bin/pdftoppm",
                 str(RUNTIME / "bin/override/pdftoppm")):
        executabil = shutil.which(cale)
        if executabil:
            return executabil
    return None


class Interfata(BaseHTTPRequestHandler):
    timeout = 60

    def trimite(self, status, continut, tip="text/plain; charset=utf-8"):
        self.antete(status, tip, len(continut))
        self.end_headers()
        self.wfile.write(continut)

    def antete(self, status, tip, marime):
        self.send_response(status)
        self.send_header("Content-Type", tip)
        self.send_header("Content-Length", str(marime))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header("X-Frame-Options", "DENY")

    def eroare(self, status, mesaj):
        self.trimite(status, mesaj.encode("utf-8"))

    def gazda_permisa(self):
        gazda = self.headers.get("Host", "").lower()
        if gazda in self.server.gazde_permise:
            return True
        self.eroare(403, "Adresa nu este configurată pentru această aplicație.")
        return False

    def do_GET(self):
        if not self.gazda_permisa():
            return
        if self.path == "/sanatate":
            self.trimite(200, b"ok")
        elif self.path == "/formate":
            continut = json.dumps({
                "formate": self.server.formate,
                "poppler": bool(self.server.pdftoppm),
                "unelte": self.server.unelte_pdf.UNELTE,
                "imagini": list(self.server.unelte_pdf.IMAGINI),
                "formateMaxMB": LIMITA // (1024 * 1024),
                "lotMaxMB": LIMITA_LOT // (1024 * 1024),
                "modServer": self.server.mod_server,
            })
            self.trimite(200, continut.encode("utf-8"), "application/json")
        elif self.path == "/":
            pagina = Path(__file__).with_name("index.html").read_bytes()
            self.trimite(200, pagina, "text/html; charset=utf-8")
        elif self.path == "/favicon.ico":
            self.trimite(204, b"")
        else:
            self.eroare(404, "Pagina nu a fost găsită.")

    def salveaza_incarcare(self, destinatie, marime):
        with destinatie.open("wb") as fisier:
            while marime:
                bloc = self.rfile.read(min(marime, 1024 * 1024))
                if not bloc:
                    raise DocumentInvalid("Transferul fișierului este incomplet.")
                fisier.write(bloc)
                marime -= len(bloc)

    def conversie(self, parametri, marime, director):
        sursa = parametri.get("sursa", ["odt"])[0].lower()
        tinta = parametri.get("tinta", ["docx"])[0].lower()
        if tinta not in self.server.formate.get(sursa, {}):
            raise ValueError("Combinația de formate nu este disponibilă.")
        if marime > LIMITA:
            raise ValueError("Limita este de 50 MB per fișier.")
        intrare = director / f"document.{sursa}"
        self.salveaza_incarcare(intrare, marime)
        extra = self.server.unelte_pdf
        if tinta in extra.FORMATURI.get(sursa, {}):
            rezultat = extra.converteste_extra(intrare, tinta, self.server.pdftoppm, director)
        else:
            if not self.server.libreoffice:
                raise DocumentInvalid("Instalează LibreOffice pentru această conversie.")
            rezultat = converteste_fisier(
                self.server.libreoffice, self.server.pdftoppm, intrare, tinta, director
            )
        return rezultat, "document"

    def operatie(self, parametri, marime, director):
        unelte = self.server.unelte_pdf
        nume = parametri.get("tip", [""])[0]
        if nume not in unelte.UNELTE:
            raise ValueError("Alege o unealtă PDF disponibilă.")
        lungime = int(self.headers.get("X-Manifest-Bytes", "0"))
        if not 0 < lungime <= min(marime, 8192):
            raise ValueError("Descrierea fișierelor este invalidă.")
        manifest = json.loads(self.rfile.read(lungime))
        if not isinstance(manifest, dict):
            raise ValueError("Descrierea fișierelor este invalidă.")
        fisiere = manifest.get("fisiere")
        optiuni = manifest.get("optiuni")
        unealta = unelte.UNELTE[nume]
        if (not isinstance(fisiere, list) or not isinstance(optiuni, dict)
                or not unealta.get("min", 1) <= len(fisiere) <= unealta.get("max", 1)):
            raise ValueError("Numărul de fișiere nu este acceptat pentru această unealtă.")
        permise = unelte.IMAGINI if nume == "imagini" else ("pdf",)
        total = lungime
        for info in fisiere:
            if (not isinstance(info, dict) or not isinstance(info.get("ext"), str) or info["ext"] not in permise
                    or type(info.get("marime")) != int or not 0 < info["marime"] <= LIMITA):
                raise ValueError("Verifică formatul fișierelor și limita de 50 MB per fișier.")
            total += info["marime"]
        if total != marime:
            raise ValueError("Dimensiunea fișierelor nu corespunde transferului.")
        cai = []
        for index, info in enumerate(fisiere, 1):
            cale = director / f"intrare-{index}.{info['ext']}"
            self.salveaza_incarcare(cale, info["marime"])
            cai.append(cale)
        return unelte.ruleaza_operatie(nume, cai, optiuni, director), nume

    def do_POST(self):
        if not self.gazda_permisa():
            return
        adresa = urlsplit(self.path)
        actiuni = {"/converteste": self.conversie, "/operatie": self.operatie}
        if adresa.path not in actiuni:
            self.eroare(404, "Pagina nu a fost găsită.")
            return
        if (self.headers.get("X-ODT-Converter") != "1"
                or self.headers.get_content_type() != "application/octet-stream"):
            self.eroare(415, "Trimite fișierul din interfața de conversie.")
            return
        self.proceseaza_fisiere(adresa, actiuni[adresa.path])

    def proceseaza_fisiere(self, adresa, actiune):
        unelte = self.server.unelte_pdf
        try:
            marime = int(self.headers.get("Content-Length", "0"))
            if marime <= 0:
                raise ValueError("Fișierul este gol.")
            if marime > LIMITA_LOT + 8192:
                self.eroare(413, "Limita este de 150 MB pentru întregul lot.")
                return
            parametri = parse_qs(adresa.query, keep_blank_values=True)
            with TemporaryDirectory(prefix="atelier-local-") as temporar:
                director = Path(temporar).resolve()
                if not self.server.locuri_conversie.acquire(blocking=False):
                    mesaj = "Serverul procesează deja alte fișiere. Încearcă din nou peste câteva secunde.".encode("utf-8")
                    self.antete(503, "text/plain; charset=utf-8", len(mesaj))
                    self.send_header("Retry-After", "5")
                    self.end_headers()
                    self.wfile.write(mesaj)
                    return
                try:
                    iesire, nume = actiune(parametri, marime, director)
                finally:
                    self.server.locuri_conversie.release()
                extensie = iesire.suffix[1:]
                tip = TIPURI.get(extensie) or unelte.TIPURI[extensie]
                with iesire.open("rb") as fisier:
                    self.antete(200, tip, iesire.stat().st_size)
                    self.send_header("Content-Disposition", f'attachment; filename="{nume}.{extensie}"')
                    self.end_headers()
                    shutil.copyfileobj(fisier, self.wfile)
        except (BrokenPipeError, ConnectionResetError, TimeoutError):
            self.close_connection = True
        except subprocess.TimeoutExpired:
            self.eroare(504, "Operația a durat prea mult.")
        except DocumentInvalid as eroare:
            self.eroare(422, str(eroare))
        except (json.JSONDecodeError, UnicodeDecodeError):
            self.eroare(400, "Descrierea fișierelor este invalidă.")
        except ValueError as eroare:
            self.eroare(400, str(eroare))
        except unelte.DATE_INVALIDE:
            self.eroare(422, "Fișierul este corupt sau formatul său nu este acceptat.")
        except RuntimeError as eroare:
            self.log_error("%s", eroare)
            self.eroare(422, "Operația a eșuat. Verifică dacă fișierul se poate deschide.")
        except OSError as eroare:
            self.log_error("%s", eroare)
            self.eroare(500, "A apărut o eroare la citirea sau scrierea fișierului.")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--host", choices=(HOST, "0.0.0.0"), default=os.getenv("ATELIER_HOST", HOST),
                        help="Adresa pe care ascultă aplicația.")
    parser.add_argument("--port", type=int, default=os.getenv("ATELIER_PORT", "0"),
                        help="Portul pe care ascultă aplicația. 0 alege un port liber.")
    parser.add_argument("--conversii-simultane", type=int,
                        default=os.getenv("ATELIER_CONVERSII_SIMULTANE", "2"))
    parser.add_argument("--gazde-permise", default=os.getenv("ATELIER_ALLOWED_HOSTS", ""),
                        help="Nume de domenii sau gazde suplimentare, separate prin virgulă.")
    parser.add_argument("--fara-browser", action="store_true", help="Afișează adresa fără a deschide browserul.")
    optiuni = parser.parse_args()
    if optiuni.host not in (HOST, "0.0.0.0") or not 0 <= optiuni.port <= 65535:
        parser.error("Verifică adresa și portul aplicației.")
    if optiuni.conversii_simultane < 1:
        parser.error("Numărul de conversii simultane trebuie să fie cel puțin 1.")
    gazde = {gazda.strip().lower() for gazda in optiuni.gazde_permise.split(",") if gazda.strip()}
    if any(not re.fullmatch(r"[a-z0-9.-]+(?::[0-9]{1,5})?", gazda) for gazda in gazde):
        parser.error("Folosește nume de gazde fără protocol sau cale.")
    try:
        import pdf_tools
    except ModuleNotFoundError as eroare:
        python_inclus = RUNTIME / "python/bin/python3"
        if python_inclus.is_file() and not os.environ.get("ATELIER_PYTHON_INCLUS"):
            os.environ["ATELIER_PYTHON_INCLUS"] = "1"
            os.execv(python_inclus, [str(python_inclus), str(Path(__file__).resolve()), *sys.argv[1:]])
        parser.error(f"Lipsește {eroare.name}. Rulează python3 -m pip install -r requirements.txt.")

    with ThreadingHTTPServer((optiuni.host, optiuni.port), Interfata) as server:
        server.gazde_permise = gazde | {f"{gazda}:{server.server_port}" for gazda in (HOST, "localhost")}
        server.locuri_conversie = BoundedSemaphore(optiuni.conversii_simultane)
        server.mod_server = optiuni.host != HOST
        server.libreoffice = gaseste_libreoffice()
        server.pdftoppm = gaseste_poppler()
        server.unelte_pdf = pdf_tools
        server.formate = {ext: optiuni for ext, optiuni in FORMATE_OFFICE.items()} if server.libreoffice else {}
        for ext, conversii in pdf_tools.FORMATURI.items():
            server.formate[ext] = {**server.formate.get(ext, {}), **conversii}
        adresa = f"http://{HOST}:{server.server_port}/"
        print(f"Deschide {adresa} în browser. Apasă Ctrl+C pentru a opri aplicația.", flush=True)
        if not optiuni.fara_browser:
            Timer(0.3, webbrowser.open, args=(adresa,)).start()
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass


if __name__ == "__main__":
    main()
