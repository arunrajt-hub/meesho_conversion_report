# Meesho Conversion Report

Loads the DRS Excel report (from Google Drive or local), computes daywise conversion per location, and pushes to **Google Sheets**. With `--sheet`, it also sends Conversion / Delivered / UN-DEL / AGEING blocks to **WhatsApp** (via `whatsapp_sheet_image` + WHAPI).

## Run locally

```bash
pip install -r requirements.txt
# Place service_account_key.json in this folder (service account must access the Sheet + Drive folder)
python meesho_conversion_report.py --sheet
```

Optional: `--no-whatsapp`, `--drive-folder FOLDER_ID`, or set `MEESHO_DRS_DRIVE_FOLDER_ID` in `.env`.

## GitHub Actions

Workflow: [`.github/workflows/meesho-conversion-report.yml`](.github/workflows/meesho-conversion-report.yml)

- **Schedule:** once daily at **12:00 PM IST** (`cron: 30 6 * * *` UTC).
- **Manual:** Actions → *Meesho Conversion Report* → *Run workflow*.

### Repository secrets (Settings → Secrets and variables → Actions)

| Secret | Required | Description |
|--------|----------|-------------|
| `SERVICE_ACCOUNT_JSON` | Yes | Full JSON of the Google service account key |
| `WHAPI_TOKEN` | For WhatsApp | WHAPI token |
| `WHATSAPP_PHONE` | For WhatsApp | Recipient(s), comma-separated |
| `MEESHO_DRS_DRIVE_FOLDER_ID` | No | Shared Drive folder with `drs_report*.xlsx` (defaults in `drive_source_utils` if unset) |
| `HTML_TO_IMAGE_SERVICE_URL` | No | e.g. Render html-to-image-service base URL — skips Chrome on the runner |

Share the target spreadsheet and Drive folder with the service account email.

## Repository

https://github.com/arunrajt-hub/meesho_conversion_report
