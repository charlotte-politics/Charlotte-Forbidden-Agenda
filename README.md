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
pip install -r requirements.txt
python check.py
python charlotte_agendas.py 60 > results.txt
python analyze.py
python money.py
python transactions.py
python report.py
python patterns.py
python visualize.py

or

python run_all.py
**
