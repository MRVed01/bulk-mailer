# Bulk Mailer + Excel Extractor (Python SMTP CLI)

Zero-dependency bulk email sender with a built-in **Excel (`.xlsx`) & CSV extractor** designed to guarantee **zero mismatching** between each recipient's email, `{{name}}`, and all other row fields.

## Why No Mismatching?
1. **Cell-coordinate parsing**: Reads `.xlsx` XML by exact cell reference (`B5`, `D5`, etc.) so blank/missing cells never shift columns left.
2. **Row-level binding & SHA-256 hash**: Every record keeps its exact `sheet`, 1-based `row_number`, and deterministic `row_hash`, logged to `sent_log.csv`.
3. **Conflict blocking**: If the same email appears twice with *different* names, sending is blocked until you fix it (or pass `--allow-conflicts`).
4. **Pre-flight template validation**: Verifies every `{{variable}}` in subject/text/HTML exists in the Excel columns before sending a single email, and blocks any unresolved placeholder.
5. **HTML escaping**: Safely escapes names/values in HTML templates (e.g., `O'Brien & Co`).

## Setup
```bash
cd /Users/vedangsharma/bulk-mailer
cp .env.example .env
```
Edit `.env` with your SMTP credentials. For **Gmail**, enable 2-Step Verification and generate an **App Password**.

Verify your SMTP login without sending anything:
```bash
python3 mailer.py --check-smtp
```

## Step 1: Inspect & Extract from Excel
List sheets in your workbook:
```bash
python3 extractor.py your_database.xlsx --list-sheets
```

Inspect column mapping, check for issues/conflicts, and export clean audit files:
```bash
python3 extractor.py your_database.xlsx \
  --sheet "Sheet1" \
  --export-clean extracted_recipients.csv \
  --export-issues issues_report.csv
```
Optional overrides (by header name OR Excel column letter):
- `--header-row 2` (if row 1 is a title banner)
- `--email-column B` or `--email-column "Email ID"`
- `--name-column A` or `--name-column "Full Name"`
  *(If separate `First Name` and `Last Name` columns exist, they are automatically combined into `{{name}}` while keeping `{{first_name}}` and `{{last_name}}` available.)*

## Step 2: Dry Run (Preview Before Sending)
```bash
python3 mailer.py \
  --excel your_database.xlsx \
  --sheet "Sheet1" \
  --subject "Quick update for {{name}}" \
  --text templates/body.txt \
  --html templates/body.html \
  --suppression suppression.example.txt \
  --dry-run
```
(Use `--csv file.csv` instead of `--excel` if your source is a CSV.)

## Step 3: Send Emails
```bash
python3 mailer.py \
  --excel your_database.xlsx \
  --sheet "Sheet1" \
  --subject "Quick update for {{name}}" \
  --text templates/body.txt \
  --html templates/body.html \
  --suppression suppression.example.txt \
  --delay 2 \
  --resume
```
It will prompt for confirmation before sending (pass `--yes` to skip the prompt).

## Useful Flags
- `--attach file.pdf` (repeatable)
- `--skip-missing-name` or `--default-name "there"`
- `--limit 25` (cap sends per run)
- `--batch-size 50 --batch-pause 15` (reconnect and pause between batches)
- `--export-clean out.csv` / `--export-issues issues.csv`
- `--log campaign_log.csv` (audit trail with `sheet`, `row_number`, `row_hash`, `email`, `name`, `status`)

## Notes
- Legacy `.xls` files should be saved as `.xlsx` or `.csv`.
- Respect provider daily limits (Gmail ~500/day, Google Workspace ~2,000/day) and only email opted-in recipients.
