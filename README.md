# PDF to Word Research Paper Cleaner

This project extracts text from academic PDFs and writes clean `.docx` files for research-paper review.

## What it does

- Reads one or more PDF papers from an input folder.
- Removes headers, footers, figure captions, table-like rows, and reference sections.
- Writes one cleaned Word document per paper.
- Can be configured to stop at References or at the Conclusion section, depending on the script you run.

## Main script

- `PDFtoDocx_Researchpaper.py` - start-to-References version
- `testseperationfunky.py` - start-to-Conclusion version
- `_verify_docx.py` - helper for checking output files

## Search-friendly name ideas

Best overall name for the codebase: `PDF to Word Research Paper Cleaner`

Other searchable options:

- `Research Paper PDF to DOCX Cleaner`
- `Academic PDF to Word Converter`
- `Paper Text Extraction for Research PDFs`

## Requirements

- `pymupdf`
- `python-docx`
- `rapidfuzz`

Install them with:

```bash
pip install pymupdf python-docx rapidfuzz
```

## Usage

Set the input and output folders in the script, then run:

```bash
python PDFtoDocx_Researchpaper.py
```
