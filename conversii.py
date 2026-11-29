"""Combinațiile de conversie și exportul paginilor PDF în PowerPoint."""

import struct
import subprocess
from zipfile import ZipFile

from odt_in_word import exporta_libreoffice, valideaza_arhiva


PAGINI_MAXIME = 100
PAGINI_IN_SLIDE_URI = "pagini-in-slide-uri"
TIPURI = {
    "pdf": "application/pdf",
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "odt": "application/vnd.oasis.opendocument.text",
    "txt": "text/plain; charset=utf-8",
    "pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    "odp": "application/vnd.oasis.opendocument.presentation",
    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "ods": "application/vnd.oasis.opendocument.spreadsheet",
    "rtf": "application/rtf",
}

DOCUMENTE = {
    "docx": "Office Open XML Text",
    "pdf": "writer_pdf_Export",
    "odt": "writer8",
    "txt": "Text (encoded):UTF8",
    "rtf": "Rich Text Format",
    "pptx": PAGINI_IN_SLIDE_URI,
}
PREZENTARI = {
    "pptx": "Impress MS PowerPoint 2007 XML",
    "pdf": "impress_pdf_Export",
    "odp": "impress8",
}
TABELE = {
    "xlsx": "Calc Office Open XML",
    "pdf": "calc_pdf_Export",
    "ods": "calc8",
}
CONVERSII = {
    **{ext: {k: v for k, v in DOCUMENTE.items() if k != ext} for ext in ("odt", "doc", "docx", "rtf")},
    **{ext: {k: v for k, v in PREZENTARI.items() if k != ext} for ext in ("odp", "ppt", "pptx")},
    **{ext: {k: v for k, v in TABELE.items() if k != ext} for ext in ("ods", "xls", "xlsx", "csv")},
    "pdf": {"pptx": PAGINI_IN_SLIDE_URI},
}

ELEMENTE_ARHIVA = {
    "odt": "content.xml", "odp": "content.xml", "ods": "content.xml",
    "docx": "word/document.xml", "pptx": "ppt/presentation.xml",
    "xlsx": "xl/workbook.xml",
}

ODP = "application/vnd.oasis.opendocument.presentation"
XML = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"'
XML += ' xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"'
XML += ' xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"'
XML += ' xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"'
XML += ' xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"'
XML += ' xmlns:xlink="http://www.w3.org/1999/xlink" office:version="1.2"'


class DocumentInvalid(Exception):
    pass


def dimensiuni_png(cale):
    with cale.open("rb") as imagine:
        return struct.unpack(">II", imagine.read(24)[16:24])


def creeaza_odp(pagini, destinatie):
    latime, inaltime = dimensiuni_png(pagini[0])
    scala = 28 / max(latime, inaltime)
    latime *= scala
    inaltime *= scala
    stiluri = f"""<office:document-styles {XML}>
      <office:automatic-styles>
        <style:page-layout style:name="format">
          <style:page-layout-properties fo:page-width="{latime:.4f}cm"
            fo:page-height="{inaltime:.4f}cm" fo:margin="0cm"
            style:print-orientation="{'landscape' if latime > inaltime else 'portrait'}"/>
        </style:page-layout>
      </office:automatic-styles>
      <office:master-styles>
        <style:master-page style:name="Standard" style:page-layout-name="format"/>
      </office:master-styles>
    </office:document-styles>"""
    slide_uri = []
    fisiere = []
    with ZipFile(destinatie, "w") as arhiva:
        arhiva.writestr("mimetype", ODP)
        arhiva.writestr("styles.xml", stiluri)
        for numar, pagina in enumerate(pagini, start=1):
            w, h = dimensiuni_png(pagina)
            scara = min(latime / w, inaltime / h)
            w *= scara
            h *= scara
            cale = f"Pictures/page-{numar}.png"
            arhiva.write(pagina, cale)
            fisiere.append(f'<manifest:file-entry manifest:full-path="{cale}" manifest:media-type="image/png"/>')
            slide_uri.append(f"""<draw:page draw:name="Pagina {numar}" draw:master-page-name="Standard">
              <draw:frame svg:x="{(latime - w) / 2:.4f}cm" svg:y="{(inaltime - h) / 2:.4f}cm"
                svg:width="{w:.4f}cm" svg:height="{h:.4f}cm">
                <draw:image xlink:href="{cale}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>
              </draw:frame>
            </draw:page>""")
        arhiva.writestr("content.xml", f"""<office:document-content {XML}>
          <office:body><office:presentation>{''.join(slide_uri)}</office:presentation></office:body>
        </office:document-content>""")
        arhiva.writestr("META-INF/manifest.xml", f"""<manifest:manifest
          xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">
          <manifest:file-entry manifest:full-path="/" manifest:version="1.2" manifest:media-type="{ODP}"/>
          <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
          <manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>
          {''.join(fisiere)}
        </manifest:manifest>""")


def converteste_fisier(libreoffice, pdftoppm, sursa, tinta, director):
    extensie = sursa.suffix[1:]
    if extensie in ELEMENTE_ARHIVA:
        try:
            valideaza_arhiva(sursa, ELEMENTE_ARHIVA[extensie])
        except RuntimeError as eroare:
            raise DocumentInvalid(str(eroare)) from eroare
    filtru = CONVERSII[extensie][tinta]
    if filtru != PAGINI_IN_SLIDE_URI:
        return exporta_libreoffice(libreoffice, sursa, tinta, filtru, director)
    if not pdftoppm:
        raise DocumentInvalid("Conversia paginilor în PowerPoint necesită Poppler (pdftoppm).")
    pdf = sursa
    if extensie != "pdf":
        pdf = exporta_libreoffice(libreoffice, sursa, "pdf", DOCUMENTE["pdf"], director)
    rezultat = subprocess.run(
        [pdftoppm, "-l", str(PAGINI_MAXIME + 1), "-scale-to", "1600", "-png", str(pdf), str(director / "pagina")],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=120,
    )
    pagini = sorted(director.glob("pagina-*.png"), key=lambda cale: int(cale.stem.rsplit("-", 1)[1]))
    if rezultat.returncode or not pagini:
        raise DocumentInvalid("Nu am putut citi paginile. Verifică dacă fișierul se deschide fără parolă.")
    if len(pagini) > PAGINI_MAXIME:
        raise DocumentInvalid(f"Conversia în slide-uri acceptă maximum {PAGINI_MAXIME} de pagini.")
    prezentare = director / "prezentare.odp"
    creeaza_odp(pagini, prezentare)
    return exporta_libreoffice(libreoffice, prezentare, tinta, PREZENTARI[tinta], director)
