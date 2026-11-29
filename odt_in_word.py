#!/usr/bin/env python3
"""Convertește documente ODT în DOCX cu LibreOffice."""

import argparse
import os
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
from zipfile import BadZipFile, ZipFile


def gaseste_libreoffice():
    executabil = shutil.which("libreoffice") or shutil.which("soffice")
    if executabil:
        return executabil

    cai = [Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")]
    if os.name == "nt":
        for variabila in ("ProgramFiles", "ProgramFiles(x86)", "ProgramW6432"):
            director = os.environ.get(variabila)
            if director:
                cai.append(Path(director) / "LibreOffice" / "program" / "soffice.com")
    return next((str(cale) for cale in cai if cale.is_file()), None)


def valideaza_arhiva(sursa, element):
    try:
        with ZipFile(sursa) as document:
            document.getinfo(element)
    except (BadZipFile, KeyError) as eroare:
        raise RuntimeError(f"Fișierul nu conține un document {sursa.suffix[1:].upper()} valid.") from eroare


def exporta_libreoffice(executabil, sursa, extensie, filtru, director):
    profil = (director / "profil").as_uri()
    rezultat = subprocess.run(
        [
            executabil,
            f"-env:UserInstallation={profil}",
            "--headless",
            "--convert-to", f"{extensie}:{filtru}",
            "--outdir", str(director),
            str(sursa),
        ],
        capture_output=True,
        text=True,
        errors="replace",
        timeout=120,
    )
    generat = director / sursa.with_suffix(f".{extensie}").name
    if rezultat.returncode or not generat.is_file() or generat.stat().st_size == 0:
        mesaj = rezultat.stderr.strip() or rezultat.stdout.strip()
        raise RuntimeError(mesaj or f"LibreOffice nu a generat fișierul .{extensie}.")
    return generat


def converteste(executabil, sursa, destinatie):
    valideaza_arhiva(sursa, "content.xml")
    with TemporaryDirectory(prefix="odt-in-word-") as temporar:
        director = Path(temporar).resolve()
        generat = exporta_libreoffice(executabil, sursa, "docx", "Office Open XML Text", director)

        with generat.open("rb") as intrare:
            iesire = destinatie.open("xb")
            try:
                with iesire:
                    shutil.copyfileobj(intrare, iesire)
            except BaseException:
                destinatie.unlink(missing_ok=True)
                raise


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("cale", type=Path, help="Fișier ODT sau folder cu fișiere ODT")
    parser.add_argument(
        "-r", "--recursiv", action="store_true", help="Include și subfolderele"
    )
    optiuni = parser.parse_args()
    cale = optiuni.cale.expanduser().absolute()

    if cale.is_dir():
        intrari = cale.rglob("*") if optiuni.recursiv else cale.iterdir()
        surse = sorted(
            fisier for fisier in intrari
            if fisier.suffix.lower() == ".odt" and fisier.is_file()
        )
    elif cale.is_file() and cale.suffix.lower() == ".odt":
        surse = [cale]
    else:
        parser.error(f"Indică un fișier ODT existent sau un folder: {cale}")

    if not surse:
        parser.error(f"Nu am găsit fișiere ODT în {cale}")

    executabil = gaseste_libreoffice()
    if not executabil:
        parser.error("Instalează LibreOffice sau adaugă comanda soffice în PATH.")

    erori = 0
    for sursa in surse:
        destinatie = sursa.with_suffix(".docx")
        if destinatie.exists() or destinatie.is_symlink():
            print(f"Omise (există deja): {destinatie}")
            continue
        try:
            converteste(executabil, sursa, destinatie)
        except FileExistsError:
            print(f"Omise (există deja): {destinatie}")
        except (OSError, RuntimeError, subprocess.TimeoutExpired) as eroare:
            print(f"Eroare la {sursa}: {eroare}", file=sys.stderr)
            erori += 1
        else:
            print(f"Convertit: {destinatie}")
    return int(erori > 0)


if __name__ == "__main__":
    sys.exit(main())
