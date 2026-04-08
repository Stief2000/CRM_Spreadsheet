# READMI Projektstatus - FreelanceFlow V2 (Codex)

Stand: 2026-04-07

## Projektziel

Kommerziell nutzbares Spreadsheet-Produkt (Excel zuerst, danach Google Sheets):

- CRM
- Angebote / Estimates
- Rechnungen / Invoices
- Teilzahlungen
- Follow-ups / Mahntracking
- Dashboard
- Druckansichten

## Aktueller Status

### Excel

- Excel Master Builder vorhanden und erweitert:
  - `build_workbook.py`
- Makro-Builder vorhanden:
  - `build_macro_workbook.py`
- Makrodatei erzeugt:
  - `FreelanceFlow_v1.xlsm`
- Schutz-Passwort:
  - `freelanceflow`
- Dashboard-Design deutlich überarbeitet (Brand-Look, Karten, Charts, Overdue-Hervorhebung)
- Print-Sheets (`Invoice_Print`, `Estimate_Print`) mit line-item Übernahme via Lookup-Logik

### Google-Sheets-Überführung (gestartet)

- Google-kompatibler Builder neu erstellt:
  - `build_google_sheets_workbook.py`
- Google-Edition erzeugt:
  - `FreelanceFlow_v1_google_sheets.xlsx`
- Migrationsdoku erstellt:
  - `docs/google_sheets_migration.md`
- Apps Script als VBA-Ersatz vorbereitet:
  - `google_apps_script/Code.gs`
  - `google_apps_script/SETUP.md`

## Wichtige Artefakte

- Excel final (Makro): `FreelanceFlow_v1.xlsm`
- Excel ohne Makro: `FreelanceFlow_v1.xlsx`
- Google Import-Datei: `FreelanceFlow_v1_google_sheets.xlsx`
- VBA Exportquellen: `vba/`
- Spezifikation: `docs/`

## Offene Punkte / Nächste Schritte

1. Google Drive Import von `FreelanceFlow_v1_google_sheets.xlsx`
2. Apps Script einfügen und Menü testen
3. Google-spezifische Feinjustierung:
   - Protected Ranges
   - Diagramm-Feinschliff
   - Eingabefluss-Tests
4. Finaler QA-Run in Google Sheets mit Sample-Workflow

## Hinweise

- Für Makros immer `.xlsm` verwenden, nicht `.xlsx`.
- Bei COM-Fehlern unter Excel: alle Excel-Prozesse schließen und neu starten.
