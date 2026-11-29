"""Operații locale pentru PDF și imagini."""

from contextlib import contextmanager
from io import BytesIO
import re
import shutil
import subprocess
from zipfile import ZIP_DEFLATED, ZipFile

from PIL import Image, ImageOps, UnidentifiedImageError
from docx import Document
from openpyxl import Workbook
import pdfplumber
from pypdf import PdfReader, PdfWriter
from pypdf.errors import PdfReadError
from reportlab.pdfgen.canvas import Canvas

from conversii import DocumentInvalid

DATE_INVALIDE = (PdfReadError, UnidentifiedImageError, Image.DecompressionBombError)
MAX_PAGINI = 100
IMAGINI = {"jpg": "JPEG", "jpeg": "JPEG", "png": "PNG", "webp": "WEBP", "bmp": "BMP", "tif": "TIFF", "tiff": "TIFF"}
TIPURI = {"zip": "application/zip", "jpg": "image/jpeg", "png": "image/png", "webp": "image/webp"}
FORMATURI = {
    "pdf": {"docx": {"nota": "Extrage text editabil. Scanările necesită OCR."},
            "xlsx": {"nota": "Extrage tabelele detectabile din PDF."},
            "txt": {},
            "jpg": {"nota": "Documentele cu mai multe pagini se descarcă în ZIP.", "poppler": True},
            "png": {"nota": "Documentele cu mai multe pagini se descarcă în ZIP.", "poppler": True}},
    **{ext: {tinta: {} for tinta in ("pdf", "jpg", "png", "webp") if IMAGINI[ext] != IMAGINI.get(tinta)}
       for ext in IMAGINI},
}
UNELTE = {
    "uneste": {"titlu": "Unește PDF", "subtitlu": "Combină mai multe fișiere în ordinea aleasă.", "min": 2, "max": 20},
    "extrage": {"titlu": "Extrage sau reordonează", "subtitlu": "Alege ordinea paginilor, de exemplu 3, 1-2.", "camp": "pagini"},
    "separa": {"titlu": "Separă PDF", "subtitlu": "Descarcă fiecare pagină ca PDF într-un ZIP."},
    "comprima": {"titlu": "Comprimă PDF", "subtitlu": "Optimizează documentul fără a reduce rezoluția imaginilor."},
    "roteste": {"titlu": "Rotește PDF", "subtitlu": "Rotește toate paginile sau doar paginile alese.", "camp": "rotire"},
    "numeroteaza": {"titlu": "Numerotează paginile", "subtitlu": "Adaugă numere în partea de jos a fiecărei pagini."},
    "protejeaza": {"titlu": "Protejează cu parolă", "subtitlu": "Criptează documentul cu AES-256.", "camp": "parola"},
    "deblocheaza": {"titlu": "Elimină parola", "subtitlu": "Deschide cu parola existentă și salvează o copie fără parolă.", "camp": "parola"},
    "imagini": {"titlu": "Imagini în PDF", "subtitlu": "Combină JPEG, PNG, WebP, BMP sau TIFF într-un document.", "min": 1, "max": 20},
}


@contextmanager
def deschide_pdf(cale, parola=None):
    with cale.open("rb") as fisier:
        cititor = PdfReader(fisier)
        if cititor.is_encrypted and (parola is None or not cititor.decrypt(parola)):
            raise DocumentInvalid("PDF-ul necesită parola corectă.")
        if not cititor.pages:
            raise DocumentInvalid("PDF-ul nu conține pagini.")
        yield cititor


def pagini_alese(text, numar):
    if not isinstance(text, str) or not text.strip() or len(text) > 1000:
        raise DocumentInvalid("Introdu pagini sau intervale, de exemplu 3, 1-2.")
    rezultat = []
    for interval in text.split(","):
        potrivire = re.fullmatch(r"\s*([0-9]{1,8})(?:\s*-\s*([0-9]{1,8}))?\s*", interval)
        if not potrivire:
            raise DocumentInvalid("Introdu pagini sau intervale, de exemplu 3, 1-2.")
        prima = int(potrivire[1])
        ultima = int(potrivire[2] or potrivire[1])
        if not 1 <= prima <= ultima <= numar:
            raise DocumentInvalid(f"Intervalul trebuie să fie între paginile 1 și {numar}.")
        if len(rezultat) + ultima - prima + 1 > 1000:
            raise DocumentInvalid("Selecția poate conține maximum 1.000 de pagini.")
        rezultat.extend(range(prima - 1, ultima))
    return rezultat


def imagini_in_pdf(surse, rezultat):
    document = PdfWriter()
    pagini = 0
    for sursa in surse:
        with Image.open(sursa) as imagine:
            for index in range(getattr(imagine, "n_frames", 1)):
                pagini += 1
                if pagini > MAX_PAGINI:
                    raise DocumentInvalid(f"Conversia acceptă maximum {MAX_PAGINI} de pagini de imagine.")
                imagine.seek(index)
                pagina = ImageOps.exif_transpose(imagine)
                pagina.thumbnail((3508, 3508))
                rgba = pagina.convert("RGBA")
                fundal = Image.new("RGB", rgba.size, "white")
                fundal.paste(rgba, mask=rgba.getchannel("A"))
                buffer = BytesIO()
                fundal.save(buffer, "PDF", resolution=144)
                buffer.seek(0)
                document.add_page(PdfReader(buffer).pages[0])
    document.write(rezultat)
    return rezultat


def separa_pdf(cititor, rezultat):
    if len(cititor.pages) > MAX_PAGINI:
        raise DocumentInvalid(f"Separarea în ZIP acceptă maximum {MAX_PAGINI} de pagini.")
    with ZipFile(rezultat, "w", ZIP_DEFLATED) as zip_file:
        for index, pagina in enumerate(cititor.pages, 1):
            document = PdfWriter()
            document.add_page(pagina)
            continut = BytesIO()
            document.write(continut)
            zip_file.writestr(f"pagina-{index:03}.pdf", continut.getvalue())
    return rezultat


def numeroteaza(document):
    for index, pagina in enumerate(document.pages, 1):
        pagina.transfer_rotation_to_content()
        latime, inaltime = float(pagina.cropbox.width), float(pagina.cropbox.height)
        margine = min(18, inaltime / 8)
        buffer = BytesIO()
        eticheta = Canvas(buffer, pagesize=(latime, inaltime))
        eticheta.setFont("Helvetica", min(10, inaltime / 8))
        eticheta.drawCentredString(latime / 2, margine, str(index))
        eticheta.save()
        buffer.seek(0)
        pagina.merge_translated_page(
            PdfReader(buffer).pages[0], float(pagina.cropbox.left), float(pagina.cropbox.bottom)
        )


def ruleaza_operatie(nume, surse, optiuni, director):
    rezultat = director / "rezultat.pdf"
    if nume == "imagini":
        return imagini_in_pdf(surse, rezultat)
    if nume == "uneste":
        document = PdfWriter()
        for sursa in surse:
            with deschide_pdf(sursa) as cititor:
                document.append(cititor)
        document.write(rezultat)
        return rezultat

    sursa, = surse
    parola = optiuni.get("parola") if nume == "deblocheaza" else None
    with deschide_pdf(sursa, parola) as cititor:
        if nume == "separa":
            return separa_pdf(cititor, rezultat.with_suffix(".zip"))
        if nume == "extrage":
            document = PdfWriter()
            document.append(cititor, pages=pagini_alese(optiuni.get("pagini", ""), len(cititor.pages)))
        else:
            document = PdfWriter(clone_from=cititor)
        if nume == "roteste":
            grade = optiuni.get("grade")
            if grade not in (90, 180, 270):
                raise DocumentInvalid("Alege un unghi de 90°, 180° sau 270°.")
            pagini = optiuni.get("pagini", "")
            selectie = pagini_alese(pagini, len(document.pages)) if pagini else range(len(document.pages))
            for index in dict.fromkeys(selectie):
                document.pages[index].rotate(grade)
        elif nume == "comprima":
            for pagina in document.pages:
                pagina.compress_content_streams(level=9)
            document.compress_identical_objects(remove_identicals=True, remove_orphans=True)
        elif nume == "numeroteaza":
            numeroteaza(document)
        elif nume == "protejeaza":
            parola = optiuni.get("parola")
            if not isinstance(parola, str) or not parola.strip() or len(parola.encode("utf-8")) > 127:
                raise DocumentInvalid("Alege o parolă de maximum 127 de octeți.")
            document.encrypt(parola, algorithm="AES-256")
        elif nume == "deblocheaza" and not cititor.is_encrypted:
            raise DocumentInvalid("Fișierul nu este protejat cu parolă.")
        document.write(rezultat)
    if nume == "comprima" and rezultat.stat().st_size >= sursa.stat().st_size:
        shutil.copyfile(sursa, rezultat)
    return rezultat


def text_din_pdf(sursa, rezultat):
    with deschide_pdf(sursa) as cititor:
        continut = [pagina.extract_text(extraction_mode="layout") or "" for pagina in cititor.pages]
    if not any(pagina.strip() for pagina in continut):
        raise DocumentInvalid("PDF-ul nu are text selectabil. Pentru scanări este necesar OCR.")
    if rezultat.suffix == ".txt":
        rezultat.write_text("\n\f\n".join(continut), encoding="utf-8")
        return
    document = Document()
    for index, pagina in enumerate(continut):
        if index:
            document.add_page_break()
        for linie in pagina.strip().splitlines():
            document.add_paragraph(linie.strip())
    document.save(rezultat)


def tabele_din_pdf(sursa, rezultat):
    workbook = Workbook()
    workbook.remove(workbook.active)
    with deschide_pdf(sursa) as cititor:
        if len(cititor.pages) > MAX_PAGINI:
            raise DocumentInvalid(f"Extragerea tabelelor acceptă maximum {MAX_PAGINI} de pagini.")
    with pdfplumber.open(sursa) as pdf:
        for index, pagina in enumerate(pdf.pages, 1):
            for numar, tabel in enumerate(pagina.extract_tables(), 1):
                foaie = workbook.create_sheet(f"Pagina {index} - Tabel {numar}")
                for valori in tabel:
                    foaie.append(valori)
                    for celula in foaie[foaie.max_row]:
                        if celula.data_type == "f":
                            celula.data_type = "s"
    if not workbook.sheetnames:
        raise DocumentInvalid("Nu am detectat tabele în acest PDF.")
    workbook.save(rezultat)


def pdf_in_imagini(sursa, tinta, pdftoppm, director, rezultat):
    if not pdftoppm:
        raise DocumentInvalid("Instalează Poppler pentru a converti PDF în imagini.")
    with deschide_pdf(sursa) as cititor:
        if len(cititor.pages) > MAX_PAGINI:
            raise DocumentInvalid(f"Conversia în imagini acceptă maximum {MAX_PAGINI} de pagini.")
    mod = "-jpeg" if tinta == "jpg" else "-png"
    iesire = subprocess.run(
        [pdftoppm, mod, "-scale-to", "1600", str(sursa), str(director / "imagine")],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=120,
    )
    pagini = sorted(director.glob(f"imagine-*.{tinta}"))
    if iesire.returncode or not pagini:
        raise DocumentInvalid("Paginile PDF nu au putut fi redate.")
    if len(pagini) == 1:
        return pagini[0]
    rezultat = rezultat.with_suffix(".zip")
    with ZipFile(rezultat, "w", ZIP_DEFLATED) as zip_file:
        for index, pagina in enumerate(pagini, 1):
            zip_file.write(pagina, f"pagina-{index:03}.{tinta}")
    return rezultat


def converteste_extra(sursa, tinta, pdftoppm, director):
    rezultat = director / f"rezultat.{tinta}"
    if sursa.suffix == ".pdf":
        if tinta in ("jpg", "png"):
            return pdf_in_imagini(sursa, tinta, pdftoppm, director, rezultat)
        if tinta == "xlsx":
            tabele_din_pdf(sursa, rezultat)
        else:
            text_din_pdf(sursa, rezultat)
        return rezultat
    if tinta == "pdf":
        return imagini_in_pdf([sursa], rezultat)
    with Image.open(sursa) as imagine:
        if getattr(imagine, "n_frames", 1) > 1:
            raise DocumentInvalid("Imaginea are mai multe cadre. Alege PDF pentru a le păstra pe toate.")
        imagine = ImageOps.exif_transpose(imagine).convert("RGBA")
        if tinta == "jpg":
            fundal = Image.new("RGB", imagine.size, "white")
            fundal.paste(imagine, mask=imagine.getchannel("A"))
            imagine = fundal
        imagine.save(rezultat, IMAGINI[tinta])
    return rezultat
