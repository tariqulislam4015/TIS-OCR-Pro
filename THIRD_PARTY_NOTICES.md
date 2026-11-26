# Third-party notices

TIS OCR Pro's own code is MIT licensed (see `LICENSE`). It is built on these open-source projects — many thanks to their authors.

## Windows app (bundled in the Installer / Portable packages)

| Component | Use | License |
|---|---|---|
| [Tesseract OCR](https://github.com/tesseract-ocr/tesseract) (UB Mannheim build) | OCR engine | Apache-2.0 |
| [tessdata_best](https://github.com/tesseract-ocr/tessdata_best) `ben`, `eng`, `osd` | Bangla / English / orientation models | Apache-2.0 |
| [PyMuPDF](https://github.com/pymupdf/PyMuPDF) / MuPDF | PDF rendering, watermark, page numbers, encryption | **AGPL-3.0** |
| [pypdf](https://github.com/py-pdf/pypdf) | merge, split, rotate, metadata | BSD-3-Clause |
| [Pillow](https://github.com/python-pillow/Pillow) | images | MIT-CMU |
| [python-docx](https://github.com/python-openxml/python-docx) | Word output | MIT |
| [ReportLab](https://www.reportlab.com/opensource/) | images → PDF | BSD |
| [cryptography](https://github.com/pyca/cryptography) | AES | Apache-2.0 / BSD |
| [tkinterdnd2](https://github.com/Eliav2/tkinterdnd2) | drag & drop | MIT |
| [Python](https://www.python.org/) + [PyInstaller](https://pyinstaller.org/) | runtime / packaging | PSF / GPL-2.0 with bootloader exception |

Because PyMuPDF is AGPL-3.0, the **binary Windows packages are distributed under the AGPL-3.0**. The complete corresponding source code is this repository (`app/`) plus the unmodified upstream projects above.

## Online version (`docs/`, loaded from public CDNs in the browser)

| Component | License |
|---|---|
| [Tesseract.js](https://github.com/naptha/tesseract.js) | Apache-2.0 |
| [PDF.js](https://github.com/mozilla/pdf.js) | Apache-2.0 |
| [pdf-lib](https://github.com/Hopding/pdf-lib) | MIT |
| [JSZip](https://github.com/Stuk/jszip) | MIT (dual MIT/GPLv3) |
| [mammoth.js](https://github.com/mwilliamson/mammoth.js) | BSD-2-Clause |
| [html2pdf.js](https://github.com/eKoopmans/html2pdf.js) | MIT |
| Fonts: Hind Siliguri, Noto Sans Bengali (Google Fonts) | SIL Open Font License 1.1 |

"PDF24" is a trademark of its owner. TIS OCR Pro is an independent project, is not affiliated with PDF24, and contains no PDF24 code or design.
