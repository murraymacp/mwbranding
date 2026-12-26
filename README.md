# Munro Wilson brand assets

Logos, accreditation marks, company details, brand colours and the code that lays
out documents and drawings.

The rules for using them are held in the Munro Wilson skills in Claude (document
presentation, drawing presentation, writing style and version control) and are not
repeated here. This repo is public, so client documents and prices are never
committed to it.

| File | Content |
| --- | --- |
| `MunroWFinal.png` | Munro Wilson logo, for white and pale backgrounds |
| `niceic_app_contractor.png` | NICEIC Approved Contractor mark |
| `image-808x1024.png` | MCS Certified mark |
| `B-Corp-Logo-Black-RGB.png`, `B-Corp-Logo-White-RGB.png` | Certified B Corporation marks |
| `MunroW - favicon.jpg` | Website icon |
| `brand.json` | Company details, registration numbers, colours, type sizes and page sizes |
| `brand.js` | Word document layout |
| `build-template.js` | Builds the blank document template |
| `letterhead.js`, `build-letter.js`, `examples/letter.example.json` | Letterhead and letters |
| `titleblock.py` | Drawing sheet and title block |

## Running it

```bash
npm install docx sharp
node build-template.js                                   # MW-Document-Template.docx
node build-letter.js --blank --credentials strip         # out/MW-Letterhead.docx
node build-letter.js letters/my-letter.json --pdf        # letter from a spec

pip install reportlab pypdf pillow
python3 titleblock.py --blank -o sheet.pdf               # blank A3 drawing sheet
python3 titleblock.py --spec spec.json --merge artwork.pdf -o drawing.pdf
```
