# PDF to Word

Convert digital PDFs with selectable text into Word (`.docx`) documents. Text and
images are positioned on pages sized to match the PDF. The converted Word file
can be previewed in the browser before opening it in Word.

## Install

```bash
npm install
```

## Run

```bash
npm run dev
```

Open [http://localhost:3000](http://localhost:3000), choose a PDF, and click
**Convert** to download the `.docx` file.

## Known limits

- Text is placed line by line, so it is not easy to edit.
- Simple ruled tables with continuous grid lines are rebuilt as editable Word
  tables with their detected border colors.
- Merged cells, unruled tables, and irregular table layouts may not be detected
  or reconstructed correctly.
- Complex vector drawings may not reproduce exactly.
- Rotated or skewed text and images are not preserved as rotated objects.
- Complex image masks or transparency may not reproduce exactly.
- Scanned PDFs are not supported; OCR is not implemented.
- The browser preview is an HTML rendering of the DOCX and may differ slightly
  from Microsoft Word.
# graynebula-pdf-to-doc
