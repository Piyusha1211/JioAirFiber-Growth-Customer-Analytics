# JioAirFiber Growth & Customer Retention Analytics

Business Analyst portfolio case study using reproducible synthetic telecom customer data.

**Data disclaimer:** This project does not use Jio internal data and does not represent actual Jio performance, targets or forecasts.

## Run on Windows PowerShell
```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python src/build_project.py
```

## Outputs
- `data/jio_airfiber_customers.csv` — 5,000 synthetic customer records
- `excel/AirFiber_Business_Model.xlsx` — customer data, KPIs, dashboard and editable scenario model
- `excel/Refresh_Report.bas` — optional VBA macro source
- `dashboard/` — chart images
- `documentation/Business_Requirements.docx` — business requirements
- `documentation/Management_Presentation.pptx` — management presentation
- `output/analysis_summary.txt` — run summary and statistical result

## Analysis notes
The complaint-group chi-square test checks for association between complaint frequency and churn. Association is not causation. Scenario assumptions are hypothetical and must not be represented as Jio forecasts.