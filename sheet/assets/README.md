Files the sheet script (BrandedPdf.gs) downloads to draw branded invoices, checked against the
SHA-256 hashes in Code.gs (ASSET_SHA256). If you replace one, update its hash there too.

- jspdf.umd.min.js: jsPDF 4.2.1 (MIT, see jspdf-LICENSE.txt)
- DejaVuSans.ttf, DejaVuSans-Bold.ttf: DejaVu fonts 2.37 (free license, see DejaVu-LICENSE.txt), the same fonts the lc8-documents skill uses
- mascot.png: the Lucky Catalog 8 mascot from the lc8-documents skill
- mascot-striped.png: the construction star (yellow stripes) on the private job file, cleaned up at twice the size
- mascot-private.png: the earlier striped star (tools/mascot_private.py), no longer used by Code.gs
- qrcode.js: qrcode-generator 2.0.4 by Kazuhiko Arase (MIT, license in the file header), for the QR code on quotes
