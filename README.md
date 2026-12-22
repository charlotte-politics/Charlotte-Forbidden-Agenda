# Charlotte-Forbidden-Agenda
A Python toolkit for collecting Charlotte City Council agendas and attachments from Legistar, extracting PDF text, and finding money mentions, vendors, and spending patterns.

## What it does

- Pulls meeting records and agenda PDFs from the Charlotte Legistar API
- Extracts text from agendas and attachments
- Finds dollar amounts and classifies them by type
- Produces Excel reports and a dashboard

## Requirements

- Python 3.10+
- `pip install -r requirements.txt`

## Quick start

```bash
python charlotte_agendas.py 60
python analyze.py
python money.py
python report.py
python patterns.py

or

python run_all.py
**
