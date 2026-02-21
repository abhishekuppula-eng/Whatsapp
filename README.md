# WhatsApp Message Sender from Excel

This script sends WhatsApp messages using your own WhatsApp account through **WhatsApp Web**.

## 1) Install
```bash
pip install pandas openpyxl pywhatkit
```

## 2) Excel format (your sample)
Your headers can be like:

- `S.No`
- `School Name`
- `Locality`
- `Address`
- `Phone Number`
- `WhatsApp Number`
- `Rating`
- `BoardAffiliated Curriculum`

At minimum, the script needs:
- a number column (default expects `WhatsApp Number`)
- either a message column OR a message template

## 3) Recommended approach (safe workflow)

### Step A: Do a dry run first
Use your current Excel and only process first 2 rows:
```bash
python send_whatsapp_from_excel.py schools.xlsx \
  --message-template "Hello {School Name}, this is a quick intro from our team." \
  --dry-run \
  --max-messages 2
```

### Step B: Send a small test batch
```bash
python send_whatsapp_from_excel.py schools.xlsx \
  --message-template "Hello {School Name}, we support schools in {Locality}. Your listed rating is {Rating}." \
  --max-messages 2 \
  --wait-time 25 \
  --gap-seconds 12
```

### Step C: Run full batch
```bash
python send_whatsapp_from_excel.py schools.xlsx \
  --message-template "Hello {School Name}, we support schools in {Locality}." \
  --wait-time 25 \
  --gap-seconds 12
```

## 4) If message is already in Excel
If your sheet has a `message` column, use:
```bash
python send_whatsapp_from_excel.py schools.xlsx --message-column "message"
```

## 5) Output report
Each run creates `send_results.csv` with status per row:
- `sent`
- `failed`
- `skipped`
- `dry_run`

## Notes
- First run may ask you to scan QR in WhatsApp Web.
- Keep reasonable delays to reduce account risk.
- Follow WhatsApp terms and local laws; avoid spam.
