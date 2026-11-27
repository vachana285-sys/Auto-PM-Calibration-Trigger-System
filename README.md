# Auto PM Calibration Trigger System

A Python-based preventive maintenance (PM) calibration tracking and reporting project integrated with a Power BI dashboard. The system processes equipment maintenance history, estimates the next maintenance due date using a rule-based interval calculation, classifies equipment status, exports reporting tables, and provides an email-alert function.

> **Data confidentiality:** This repository does not include the original industry dataset. The source data is restricted and must not be shared publicly. Anyone wishing to run the project must use an authorized dataset of their own. Do not upload company data, equipment records, or confidential information to this repository.

## Project overview

Manual preventive-maintenance and calibration tracking can make it difficult to identify equipment approaching or passing its due date. This project aims to support maintenance monitoring by processing equipment records and presenting useful status and performance information through Power BI.

## Key functionality

- Reads an Excel workbook containing equipment details and monthly maintenance history.
- Detects the likely header row and maps equipment, plant/cell, frequency, and date columns.
- Converts monthly maintenance entries into individual maintenance events and parses supported date formats.
- Calculates intervals between maintenance events and applies the project's short-interval outlier rule.
- Uses historical intervals, with a frequency-based/default fallback, to estimate the next maintenance due date.
- Classifies equipment as **Overdue**, **Due Today**, **Due Soon**, or **Upcoming**.
- Produces PM reporting tables and exports CSV files for Power BI.
- Includes a function to prepare and send email summaries for overdue, due-today, and due-soon equipment when valid SMTP settings are configured.

## Technology stack

- Python
- pandas
- NumPy
- Excel input (`.xlsx`)
- CSV exports
- Microsoft Power BI Desktop (`.pbix`)
- SMTP email (Python standard library)

## Repository contents

```text
Auto-PM-Calibration-Trigger-System/
├── auto_pm_calibration.py
├── requirements.txt
├── .gitignore
├── README.md
├── Dashboard/
│   └── Auto_PM_Calibration_Dashboard.pbix
└── Documentation/
    ├── AutoPM_MiniProject_Report.pdf
    └── Project_Presentation.pdf
```

The folder and filenames above are a suggested layout. Adjust them to match the files actually committed to this repository.

## Data privacy and input requirements

The original industry Excel dataset is intentionally not included because it is restricted. The Python script expects an Excel workbook supplied locally by an authorized user.

The current script uses a local Excel file path configured inside the script. Update that path for your environment before running it. The workbook is expected to contain equipment-identification information and monthly maintenance-history columns (for example, Jan through Dec). The script attempts to identify columns for equipment ID, plant, cell/VSM, maintenance frequency, and plan date from their headers.

Because the actual source workbook is confidential and is not distributed, the exact input schema and column names should be confirmed against the authorized workbook before execution. Do not replace restricted data with real company data in a public repository.

## Setup

1. Install Python 3.10 or later.
2. Clone or download this repository.
3. Create and activate a virtual environment (recommended).
4. Install the dependencies:

```bash
python -m venv .venv
```

Windows:

```bash
.venv\Scripts\activate
```

macOS/Linux:

```bash
source .venv/bin/activate
```

Then:

```bash
pip install -r requirements.txt
```

## Configuration before running

Open `auto_pm_calibration.py` and configure the input Excel workbook path and CSV export directory for your own machine. The current script contains local Windows/OneDrive paths, so these must be changed before execution.

The script exports the following files to its configured export directory:

- `pred_results.csv`
- `pm_plan_actual.csv`
- `pm_monthly.csv`
- `pm_yearly.csv`
- `plant_vsm_summary.csv` (when the required plant/cell grouping columns are available)

### Email alerts

Email delivery requires a valid SMTP server, port, sender account, recipient, and credentials. Do not commit passwords, app passwords, tokens, or private email configuration to GitHub. Configure credentials through environment variables or another secure local configuration method.

The script contains an email-alert function, but scheduling it to run daily requires a separate scheduler (for example, Windows Task Scheduler or cron) and a correctly configured execution entry point. Verify the script's main-entry condition and email configuration before enabling scheduled email delivery.

## Running the project

After configuring the authorized Excel input path and export directory, run:

```bash
python auto_pm_calibration.py
```

The script should process the workbook and write the reporting CSV files to the configured export folder. Actual output depends on the structure and quality of the input workbook.

## Power BI dashboard

Open the `.pbix` file using Microsoft Power BI Desktop. If the dashboard uses locally generated CSV files, update the data-source paths in Power BI to point to the CSV export directory on your computer, then refresh the model.

Dashboard screenshots may be added to the repository to give visitors a quick preview. Ensure screenshots do not reveal confidential equipment identifiers, company names, or operational data.

## Limitations and notes

- This implementation uses rule-based interval calculations; it is not a trained machine-learning prediction model.
- Predictions depend on the quality and availability of historical maintenance records.
- A default interval is used when historical and frequency-based interval information is unavailable; review this assumption for your own use case.
- The original industrial dataset is not distributed, so results cannot be reproduced without an authorized compatible input workbook.
- Email alerts and daily scheduling require environment-specific configuration and testing.

## Project documentation

The `Documentation/` folder may contain the academic project report and presentation. These documents describe the project background, requirements, design, implementation, testing, and results.

## Contributors

- Vachanashree Patil
- Sohan Kallur
- Abhishek Elaganti

## Disclaimer

This repository is provided for academic/project demonstration purposes. It does not include the restricted industrial dataset. Do not use generated due dates as the sole basis for safety-critical maintenance or calibration decisions; validate the calculations and schedules with the responsible maintenance team.
