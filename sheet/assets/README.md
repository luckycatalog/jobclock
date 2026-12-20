Files the sheet script (BrandedPdf.gs) downloads to draw branded invoices, checked against the
SHA-256 hashes in Code.gs (ASSET_SHA256). If you replace one, update its hash there too.

- jspdf.umd.min.js: jsPDF 4.2.1 (MIT, see jspdf-LICENSE.txt)
- DejaVuSans.ttf, DejaVuSans-Bold.ttf: DejaVu fonts 2.37 (free license, see DejaVu-LICENSE.txt), the same fonts the lc8-documents skill uses
- mascot.png: the Lucky Catalog 8 mascot from the lc8-documents skill
- mascot-private.png: the same mascot with yellow construction stripes (tools/mascot_private.py), for the private job file
