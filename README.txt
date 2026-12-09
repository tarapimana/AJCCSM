# Offline Inventory prototype

## Included functions
- Import Excel (`.xlsx`, `.xlsm`) or CSV using the **Stock Take Register** layout.
- Import preview and confirmation.
- `Physical Qty` replaces the saved quantity for matching SKU + Outlet/Location + Batch/Lot.
- Blank Physical Qty is skipped; explicit zero is imported as zero.
- Products absent from the report remain unchanged.
- Export inventory to Excel or CSV.
- Barcode lookup and barcode-to-product linking.
- Camera scanning where browser BarcodeDetector is supported.
- Inventory summary and import history.

## Run on Windows
1. Install Python 3.10 or newer.
2. Extract this ZIP to a folder.
3. Open Command Prompt in that folder.
4. Run:
   ```
   py -m pip install -r requirements.txt
   py app.py
   ```
5. Open http://127.0.0.1:5000 in Chrome or Edge on the same computer.

The database is stored locally in `inventory.db` in this folder. Back up that file regularly.

## Camera note
Camera scanning requires a secure browser context (HTTPS or localhost) and camera permission. It is browser-dependent; Chromium browsers with the BarcodeDetector API are the best first test. Manual barcode entry/USB scanner input is also supported.

## Important prototype notes
- This is a local single-computer prototype, not yet an installable PWA.
- It stores data in a local SQLite file on the computer running the app.
- The server listens on the local network (`0.0.0.0`) so another device can reach it at `http://<computer-ip>:5000`. However, phone camera access generally requires HTTPS; plain local-network HTTP will usually block camera permission. To use the phone camera, put this local app behind a trusted HTTPS reverse proxy/tunnel on your network. The computer's own camera can be tested at `http://127.0.0.1:5000`.
- The `Stock Take Register` sheet is preferred. The importer locates the header row by `SKU Code` and `Physical Qty`, so it tolerates title rows above the table.
- If the same SKU appears in multiple locations or batches, each location/batch is maintained as a separate inventory record.
- `.xls` legacy files are not supported by this first prototype; save them as `.xlsx` or `.csv`.
