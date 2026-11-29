# Atelier PDF

Aplicație locală cu drag-and-drop pentru conversii de fișiere și operații PDF.

## Pornire

```sh
python3 server.py
```

Browserul se deschide automat. Adresa locală apare și în Terminal. Oprești aplicația cu `Ctrl+C`.

Pe un alt computer, instalează Python 3.10 sau mai nou și pachetele proiectului într-un mediu virtual.

```sh
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python server.py
```

Pe Windows, activează mediul cu `.venv\Scripts\activate` din Command Prompt. LibreOffice permite conversiile Office. Poppler, disponibil prin comanda `pdftoppm`, permite redarea paginilor pentru PDF în imagini și conversiile cu câte o pagină pe slide. Aplicația folosește aceste programe dacă le găsește instalate.

## Docker pe propriul computer

Din folderul proiectului, cu Docker și pluginul Compose pornite:

```sh
docker compose -f compose.yaml -f compose.local.yaml up --build -d
```

Deschide `http://127.0.0.1:8080`. Imaginea include Python, LibreOffice, Poppler și fonturile pentru conversii.

```sh
docker compose -f compose.yaml -f compose.local.yaml down
```

## Publicare pe un VPS

1. Copiază proiectul pe un server cu Docker și Compose. Direcționează în DNS un domeniu sau subdomeniu către server. Lasă porturile TCP 80 și 443 disponibile pentru Caddy.
2. Copiază `.env.live.example` în `.env.live` și completează `ATELIER_DOMAIN` cu domeniul fără `https://`. Completează și `ATELIER_USER`.
3. Generează hashul parolei. Comanda îți cere parola în terminal.

   ```sh
   docker run --rm -it caddy:2.10-alpine caddy hash-password
   ```

   Copiază hashul rezultat între ghilimele simple la `ATELIER_PASSWORD_HASH` în `.env.live`. Ghilimelele păstrează caracterele `$` din hash.
4. Pornește containerele.

   ```sh
   docker compose --env-file .env.live -f compose.yaml -f compose.live.yaml up --build -d
   ```

   Deschide domeniul prin HTTPS. Caddy obține certificatul și cere utilizatorul și parola la intrare. Portul aplicației rămâne pe rețeaua Docker. Documentele încărcate și fișierele generate sunt temporare, în `/tmp` din container. Volumele Caddy păstrează certificatele și configurația proxy-ului.

Pentru starea containerelor, folosește aceeași comandă Compose cu `ps` în loc de `up --build -d`. Limita implicită este de două conversii simultane. O poți ajusta cu `ATELIER_CONVERSII_SIMULTANE`, ținând cont de memoria disponibilă.

## Ce poți converti

- Word, ODT și RTF în DOCX, ODT, PDF, TXT, RTF sau PowerPoint.
- Prezentări PPT, PPTX și ODP în PPTX, ODP sau PDF.
- Foi XLS, XLSX, ODS și CSV în XLSX, ODS sau PDF.
- PDF în Word sau TXT prin extragerea textului, în Excel prin detectarea tabelelor, în PowerPoint cu o imagine pe slide sau în JPG și PNG. Pentru un PDF cu mai multe pagini, imaginile se descarcă în ZIP.
- JPEG, PNG, WebP, BMP și TIFF în PDF sau în formatele de imagine disponibile. Unealta **Imagini în PDF** combină mai multe imagini în ordinea aleasă.

**Conversii rapide** afișează perechile folosite des, inclusiv ODT → Word, ODT → PDF, Word → PDF și Word → PowerPoint. Folosește **Alegere per fișier** pentru un lot cu formate diferite. Pentru scanările fără text selectabil, aplicația poate reda paginile ca imagini sau slide-uri. Extragerea textului nu include OCR și nu reproduce integral aspectul paginii.

Din meniul lateral poți uni, separa, comprima, roti, numerota, extrage și reordona pagini PDF. Poți adăuga o parolă sau elimina parola existentă dacă o cunoști. Compresia păstrează rezoluția imaginilor.

Limita este de 50 MB per fișier. Operațiile pe loturi acceptă până la 20 de fișiere și 150 MB în total. Conversiile în imagini sau slide-uri, separarea și extragerea tabelelor acceptă până la 100 de pagini. Aplicația îți oferă rezultatele pentru descărcare.
