# coco-test-fixtures

Syntetiske, ufarlige testfiler for funksjonstest av dokumentverktøy (lesing av Word, Excel og ZIP).

> **Alt innhold er fiktivt.** «Testby skole» er et oppdiktet prosjekt.
> - Filene inneholder ingen reelle prosjekter, personer, adresser, organisasjoner eller avtaler.
> - De inneholder ingen personopplysninger, nøkler eller kildekode.
> - Hvert dokument er merket «Syntetisk testdokument – COCO testdata».

Filene er laget deterministisk med python-docx, Pillow og exceljs, med faste tidsstempler (2026-01-01) og forfatter
«COCO testdata». Repoet kan slettes eller arkiveres når testen er ferdig.

## Filer

| Fil | Fil (byte) | Utpakket | XML totalt | Bilder | Hoveddel | Deler |
|---|---|---|---|---|---|---|
| `rich.zip` | 79 220 | 82 538 B (2 filer) | – | – | – | 2 |
| ↳ `prosjekt/rapport.docx` | 75 073 | 0,83 MB | 0,79 MB | 0,03 MB | `document.xml` 0,004 MB | 20 |
| ↳ `prosjekt/arealprogram.xlsx` | 7 465 | 0,02 MB | 0,02 MB | – | `workbook.xml` 0,001 MB | 17 |
| `test-word-3mb.docx` | 3 068 774 (2,93 MiB) | 4,28 MB | 1,42 MB | 2,85 MB | `document.xml` 0,64 MB | 22 |
| `test-word-10mb.docx` | 10 046 628 (9,58 MiB) | 11,54 MB | 2,06 MB | 9,47 MB | `document.xml` 1,28 MB | 27 |

MB i tabellen er MiB (1 048 576 byte).

**Innhold:**
- **`rich.zip`** er et ordinært ZIP-arkiv med to Office-filer. DOCX- og XLSX-filer er selv ZIP-containere etter
  OOXML-standarden. Det er forventet, og arkivet inneholder ingen andre nestede ZIP-arkiver.
  - **`prosjekt/rapport.docx`:** en kort rapport med overskrift, avsnitt, en tabell (Rom / NTA m2) og én liten
    PNG-figur.
  - **`prosjekt/arealprogram.xlsx`:**
    - Arket «Arealprogram» har romliste, formel (`B*C`) og en sammenslått kontrollcelle.
    - Arket «Kostnader» har tre poster.
- **`test-word-3mb.docx`:** en fiktiv forprosjektrapport med overskrifter, punktliste, cirka 1500 nummererte avsnitt
  («Avsnitt 1.» og videre), 6 tabeller (romprogram, kostnader, fremdrift) og 3 PNG-figurer.
- **`test-word-10mb.docx`:** samme oppbygning, med cirka 3000 avsnitt, 12 tabeller og 8 PNG-figurer.

**Om størrelsen:** filstørrelsen på de to store DOCX-filene skyldes hovedsakelig bildene, som er syntetiske figurer
med fargestøy.
- Ved tolkning blir bildene plassholdere, så belastningen styres av `document.xml` (0,64 og 1,28 MB).
- Filene tester derfor nedlasting og utpakking av store DOCX-filer, men **ikke maksimal kapasitet for teksttunge
  Word-dokumenter**.

## Forventede resultater

Kjør kallene ett om gangen. Parallelle dokumentkall kan bli avvist med «Serveren behandler andre dokumenter.
Prøv igjen om litt.».

| # | Verktøy og argumenter | Forventet |
|---|---|---|
| 1 | `document_get_info` på `rich.zip` | `detectedFormat: zip-or-office`, `sizeBytes: 79220` |
| 2 | `document_list_zip` på `rich.zip` | `totalFiles: 2`, `totalUncompressedBytes: 82538`. `prosjekt/rapport.docx` (75 073 B, `docx`, `document_read_zip_word`) og `prosjekt/arealprogram.xlsx` (7 465 B, `xlsx`, `document_read_zip_excel`). `encrypted: false` og `nestedZip: false` for begge |
| 3 | `document_read_zip_word`, path `prosjekt/rapport.docx` | `truncated: false`. Teksten inneholder «KONTROLLTEKST ZIP-WORD», tabellcellene «Klasserom», «60», «Gymsal», «450», og «Samlet BTA 12 500 m2. B/N-faktor 1,45.» |
| 4 | `document_read_zip_excel`, path `prosjekt/arealprogram.xlsx` | Se under |
| 5 | `document_read_word` på `test-word-3mb.docx` | Se under |
| 6 | `document_read_word` på `test-word-10mb.docx` | Som nr. 5, men med «(10MB)» og «KONTROLLTEKST START 10MB». Siste synlige avsnitt er «Avsnitt 200.» |
| 7 | `document_get_info` på de to DOCX-filene | `detectedFormat: zip-or-office`, `sizeBytes` 3068774 og 10046628 |
| 8 | `document_read_zip_word`, path `prosjekt/arealprogram.xlsx` (negativ) | «Dokumentet har feil filformat.» |
| 9 | `document_read_zip_word`, path `prosjekt/finnes-ikke.docx` (negativ) | «Filen finnes ikke i ZIP-arkivet. Bruk eksakt path fra listingen.» |

**Nr. 4, `document_read_zip_excel`:**
- `availableSheets: ["Arealprogram", "Kostnader"]` og `truncated: false`.
- Arket Arealprogram:
  - rad 1: Rom, NTA m2, Antall, Sum NTA m2
  - rad 2: Klasserom, 60, 24, 1440 (formelresultat)
  - rad 3: Gymsal, 450, 1, 450
  - rad 7: «KONTROLLTEKST ZIP-EXCEL: …», sammenslått over A7:D7
- Arket Kostnader:
  - rad 2: Byggekostnad, 182000000
  - rad 4: Reserve, 15000000

**Nr. 5, `document_read_word` på `test-word-3mb.docx`:**
- **Forventet avkorting:** `truncated: true`, og teksten er nøyaktig 80 000 tegn.
- Teksten begynner med «Testby skole – forprosjektrapport (3MB)» og inneholder «KONTROLLTEKST START 3MB».
- Tabell 1 inneholder Klasserom 24 60 1440 og Gymsal 1 450 450.
- Siste synlige avsnitt er «Avsnitt 204.».
- «KONTROLLTEKST SLUTT 3MB» er **ikke** med, fordi teksten er avkortet.

**Ingen kontrollert ressursavvisning er forventet:**

| Grense | Verdi | Disse filene |
|---|---|---|
| Nedlasting | 15 MB | Største DOCX er 9,58 MiB |
| ZIP | 50 MB | `rich.zip` er 79 KB |
| Utpakket per del | 24 MB | – |
| Utpakket per dokument | 64 MB | 11,54 MB |
| Heap per tolkning | 512 MB | Høyeste heap i worker målt lokalt: 28–48 MB |

## Integritet

Kontroller filene med SHA-256-summene i `SHA256SUMS.txt`:
- Linux eller macOS: `sha256sum -c SHA256SUMS.txt` (macOS: `shasum -a 256 -c SHA256SUMS.txt`)
- Windows PowerShell: `Get-FileHash .\test-word-3mb.docx -Algorithm SHA256`
