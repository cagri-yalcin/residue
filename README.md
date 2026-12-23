# 🗂️ Residue

[![tests](https://img.shields.io/github/actions/workflow/status/cagri-yalcin/residue/tests.yml?branch=main&label=tests&logo=github)](https://github.com/cagri-yalcin/residue/actions/workflows/tests.yml)
![JavaScript](https://img.shields.io/badge/JavaScript-no_framework-F7DF1E?logo=javascript&logoColor=black)
![privacy](https://img.shields.io/badge/your_file-stays_with_you-6b1f9c)
![license](https://img.shields.io/badge/license-MIT-blue)

**What is still inside the file you are about to send?** Deleting a sentence, hiding a sheet or drawing a
black box often changes only what you see. Residue reads what the other side could read.

### [Open it in the browser](https://cagri-yalcin.github.io/residue/)

![A price list: the hidden column shows what the shop pays, a hidden sheet holds two salaries](docs/demo.png)

*An example from the page, made up. Excel shows this workbook with one sheet and two columns.*

Your file stays on your computer. The page has no server, and its
[Content-Security-Policy](site/index.html) forbids the browser to contact any other address.

## What it finds

| | |
|---|---|
| **Word** | deleted and moved text, comments, hidden or white text, whole pictures behind a crop, values left by macros |
| **Excel** | hidden sheets (also those Excel does not list), rows and columns, invisible cells, all rows behind a pivot table, words of deleted cells, values from other workbooks, database connections, old values of shared workbooks |
| **PowerPoint** | hidden slides, notes of the speaker, things beside the slide, the workbook behind a chart |
| **PDF** | text under boxes and pictures, text in the colour of the paper, text from earlier versions of the file, hidden layers and form fields, text cut off by a crop, attachments |
| **Pictures** | the place, names, a preview from before the crop, films and data behind the end, prompts of picture generators |
| **All** | who made it, folders on your computer, files inside the file, which are opened and read as well |

It shows the thing itself, says how to remove it, and changes nothing. What it could not read is named, and such a
file is never called clean.

### On the command line

```bash
git clone https://github.com/cagri-yalcin/residue && cd residue && npm ci
node bin/residue.js report.pdf offer.docx         # or --json
```

| Exit code | Meaning |
|---:|---|
| 0 | none of the above was found (names and properties may be listed) |
| 1 | something is still inside |
| 2 | not all of it could be read |

## How the claims are checked

**Pairs.** [`scripts/make_files.py`](scripts/make_files.py) makes 52 pairs of files with real programs: LibreOffice, openpyxl,
XlsxWriter, python-docx, python-pptx, reportlab, pypdf, qpdf, Pillow. One of each pair holds a hidden secret, the
other is clean but full of things that look suspicious: white headings on dark cells, a yellow highlighter, a properly
blacked-out page. The secret has to be shown word for word, and the clean twin may give no alarm. 13 of the pairs were
opened and saved again by LibreOffice, so that another program wrote them.

**Files of others, Office.** [`scripts/compare.py`](scripts/compare.py) takes the 659 Word, Excel and PowerPoint files of the
[test collection of Apache POI](https://github.com/apache/poi/tree/trunk/test-data) and asks openpyxl, python-docx and python-pptx
the same questions. In all 61 cases where one side sees hidden sheets, hidden rows, comments, notes, hidden slides or deleted
text, the other side sees the same.

**Files of others, PDF.** On 23 December 2026 I ran it on the 1,133 files of the
[test collection of pdf.js](https://github.com/mozilla/pdf.js/tree/master/test/pdfs). At first it saw covered text in 31 files, and most
of that was wrong: it did not know that a clip can cut a box, or that letters can be windows. A second program, MuPDF, painted each place, and I
looked at those where the two disagreed. After the repairs 8 files were left with covered or paper-coloured text. One of them is still wrong
(white text on a ground that Residue does not recognise).

```bash
npm ci && npm test                         # 111 tests
npm run vendor && python scripts/check_page.py    # the page in Chromium: no request may leave it
```

## What it does not do

- It does not clean the file. Use what it says under "To remove it", and look again.
- Old formats (.doc, .xls, .ppt), files with a password, macros and the data model of Power Pivot are named as not read.
- What a picture shows is not looked at: a name in a screenshot, or a blurred face.
- Text is found under rectangles and pictures, not under shapes with curves. Text that runs from top to bottom is left out.
- An invisible layer of text behind a scan is mentioned as normal. If something in the scan was blacked out, read that layer.
- Three of the 1,133 PDF files could not be read to the end. Two take longer than the limit of 90 seconds on the command line; one, made to
  test readers, uses up the memory and ends the program.
- Metadata alone is the field of [mat2](https://github.com/jvoisin/mat2), which also removes it. Badly blacked-out PDF files are the field of
  [x-ray](https://github.com/freelawproject/x-ray).

Reading PDF is the work of [pdf.js](https://github.com/mozilla/pdf.js) (Apache-2.0), the only dependency.

Developed with Claude (AI); every claim above is backed by a test or by a command you can run.

## Türkçe özet

Göndermek üzere olduğun dosyanın içinde ne kaldı? Bir cümleyi silmek, bir sayfayı gizlemek ya da üstüne siyah kutu çizmek
çoğu zaman yalnızca görüntüyü değiştirir. Residue; Word, Excel, PowerPoint, PDF ve fotoğrafların içinde kalanı gösterir:
silinmiş cümleler, gizli sayfa ve sütunlar, kutu altındaki yazılar, fotoğrafın çekildiği yer. Dosya bilgisayardan çıkmaz.
