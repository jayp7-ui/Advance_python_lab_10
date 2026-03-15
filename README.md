# Lab 10 — Automated Multi-Format Sales Report Pipeline

## Project Structure

```
sales_pipeline_project/
├── sales_pipeline.py      # Main pipeline (Extract → Transform → Generate → Deliver)
├── requirements.txt       # Pinned dependency versions
├── setup_and_run.sh       # One-shot: creates venv, installs deps, runs pipeline
├── README.md
└── reports/               # Output folder (created automatically)
    ├── sales_report_YYYY-MM-DD.xlsx
    ├── sales_report_YYYY-MM-DD.html
    └── sales_report_YYYY-MM-DD.pdf
```

## Quick Start (any machine with Python 3.8+)

```bash
# 1. Make the setup script executable
chmod +x setup_and_run.sh

# 2. Run — creates venv, installs packages, generates all three reports
./setup_and_run.sh
```

## Manual Setup (step by step)

```bash
# Create virtual environment
python3 -m venv venv

# Activate it
source venv/bin/activate          # macOS / Linux
venv\Scripts\activate.bat         # Windows CMD
venv\Scripts\Activate.ps1         # Windows PowerShell

# Install dependencies
pip install -r requirements.txt

# Run the pipeline
python sales_pipeline.py

# Deactivate when done
deactivate
```

## Dependencies

| Package     | Version  | Purpose                          |
|-------------|----------|----------------------------------|
| pandas      | 3.0.1    | Data loading, transform, aggregation |
| openpyxl    | 3.1.5    | Excel (.xlsx) generation         |
| Jinja2      | 3.1.6    | HTML report templating           |
| reportlab   | 4.4.10   | PDF generation + bar chart       |
| matplotlib  | 3.10.8   | (available for custom chart extensions) |

## Email Delivery (optional)

Set environment variables before running:

```bash
export REPORT_SENDER_EMAIL="your@gmail.com"
export REPORT_SENDER_PASSWORD="your-app-password"
export REPORT_RECIPIENT_EMAIL="recipient@example.com"
```

Then in `sales_pipeline.py`, change the last block to:

```python
run_pipeline(
    send_mail = True,
    sender    = os.getenv("REPORT_SENDER_EMAIL"),
    password  = os.getenv("REPORT_SENDER_PASSWORD"),
    recipient = os.getenv("REPORT_RECIPIENT_EMAIL"),
)
```

> **Security note:** Never hardcode credentials. Use environment variables,
> a `.env` file (add to `.gitignore`), or a secrets manager in production.
