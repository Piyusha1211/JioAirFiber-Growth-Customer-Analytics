from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from scipy.stats import chi2_contingency
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.chart import BarChart, Reference
from docx import Document
from pptx import Presentation
from pptx.util import Pt

ROOT = Path(__file__).resolve().parents[1]
for folder in ["data", "output", "documentation", "excel", "dashboard"]:
    (ROOT / folder).mkdir(exist_ok=True)

rng = np.random.default_rng(42)
n = 5000
cities = rng.choice(
    ["Mumbai","Pune","Delhi","Bengaluru","Hyderabad","Chennai","Kolkata","Ahmedabad","Jaipur","Lucknow"], n
)
region_map = {"Mumbai":"West","Pune":"West","Ahmedabad":"West","Delhi":"North",
              "Jaipur":"North","Lucknow":"North","Bengaluru":"South","Hyderabad":"South",
              "Chennai":"South","Kolkata":"East"}
region = pd.Series(cities).map(region_map).to_numpy()
plan = rng.choice(["Basic","Standard","Premium"], n, p=[.38,.42,.20])
price = {"Basic":399,"Standard":599,"Premium":899}
bill = np.array([price[x] for x in plan]) + rng.normal(0,18,n)
tenure = rng.integers(1,49,n)
complaints = rng.poisson(.65,n)
network = rng.random(n) < np.clip(.08 + complaints*.11,.05,.75)
digital = rng.choice(["Subscribed","Not subscribed"],n,p=[.34,.66])
installation = np.clip(rng.normal(4.5,2.2,n),1,15).round().astype(int)
usage = np.clip(rng.normal(420,150,n) + (plan=="Premium")*100,30,1200).round(1)
logit = -3.05 + .42*complaints + .95*network + .65*(tenure<=6) + .055*(installation-4) - .30*(digital=="Subscribed")
prob = 1/(1+np.exp(-logit))
churn = np.where(rng.random(n)<prob,"Yes","No")
df = pd.DataFrame({
    "Customer_ID":[f"JAF{i:05d}" for i in range(1,n+1)],
    "City":cities,"Region":region,"Customer_Type":np.where(tenure<=3,"New","Existing"),
    "Plan_Type":plan,"Monthly_Bill_INR":np.maximum(299,bill).round().astype(int),
    "Data_Usage_GB":usage,"Installation_Days":installation,"Complaints":complaints,
    "Network_Issues":np.where(network,"Yes","No"),"Customer_Tenure_Months":tenure,
    "Digital_Service":digital,"Churn":churn
})
df.to_csv(ROOT/"data"/"jio_airfiber_customers.csv",index=False)

active = df[df.Churn=="No"]
churn_rate = (df.Churn=="Yes").mean()
arpu = active.Monthly_Bill_INR.mean()
revenue = active.Monthly_Bill_INR.sum()
df["Complaint_Group"] = np.where(df.Complaints>=2,"2+ complaints","0-1 complaints")
tab = pd.crosstab(df.Complaint_Group,df.Churn)
chi2,p_value,_,_ = chi2_contingency(tab)
by_region = df.groupby("Region").agg(
    Customers=("Customer_ID","count"),
    Churn_Rate=("Churn",lambda s:(s=="Yes").mean()*100)
).reset_index()
by_plan = df.groupby("Plan_Type").agg(
    Customers=("Customer_ID","count"),
    Avg_Bill=("Monthly_Bill_INR","mean"),
    Churn_Rate=("Churn",lambda s:(s=="Yes").mean()*100)
).reset_index()

# Charts for the portfolio.
ax = by_region.plot(x="Region",y="Churn_Rate",kind="bar",legend=False,figsize=(8,4))
ax.set_ylabel("Churn rate (%)"); ax.set_title("Churn rate by region")
plt.tight_layout(); plt.savefig(ROOT/"dashboard"/"churn_by_region.png",dpi=150); plt.close()
ax = df.groupby("Complaint_Group").Churn.apply(lambda s:(s=="Yes").mean()*100).plot(kind="bar",figsize=(7,4))
ax.set_ylabel("Churn rate (%)"); ax.set_title("Churn by complaint group")
plt.tight_layout(); plt.savefig(ROOT/"dashboard"/"churn_by_complaints.png",dpi=150); plt.close()

# Excel workbook: data, KPI summary, dashboard and scenario model.
wb=Workbook()
dash=wb.active; dash.title="Dashboard"
data_ws=wb.create_sheet("Customer Data")
kpi=wb.create_sheet("KPI Summary")
model=wb.create_sheet("Scenario Model")
def header(ws):
    for c in ws[1]:
        c.font=Font(bold=True,color="FFFFFF")
        c.fill=PatternFill("solid",fgColor="17365D")
data_ws.append(list(df.columns))
for row in df.itertuples(index=False,name=None): data_ws.append(list(row))
header(data_ws); data_ws.freeze_panes="A2"; data_ws.auto_filter.ref=data_ws.dimensions
kpi_rows=[
    ["Metric","Value","Definition"],
    ["Total customers",len(df),"Synthetic customer records"],
    ["Active customers",len(active),"Churn = No"],
    ["Churn rate",churn_rate,"Churned / total"],
    ["Active monthly revenue (INR)",int(revenue),"Sum of active customer bills"],
    ["ARPU proxy (INR)",round(arpu,2),"Average active customer monthly bill"],
    ["Chi-square p-value",p_value,"Complaint group vs churn association"]
]
for row in kpi_rows:kpi.append(row)
header(kpi)
dash["A1"]="JioAirFiber Business Analytics Dashboard"
dash["A1"].font=Font(bold=True,size=16,color="17365D")
for i,row in enumerate(kpi_rows[1:],3):
    dash.cell(i,1,row[0]);dash.cell(i,2,row[1])
dash["D3"]="Region";dash["E3"]="Churn rate (%)"
for i,row in enumerate(by_region.itertuples(index=False,name=None),4):
    dash.cell(i,4,row[0]);dash.cell(i,5,round(row[2],2))
chart=BarChart();chart.title="Churn rate by region"
chart.add_data(Reference(dash,min_col=5,min_row=3,max_row=3+len(by_region)),titles_from_data=True)
chart.set_categories(Reference(dash,min_col=4,min_row=4,max_row=3+len(by_region)))
dash.add_chart(chart,"G3")
model_rows=[
 ["Assumption / Output","Value","Explanation"],
 ["Active customers",len(active),"Baseline active customers"],
 ["ARPU (INR)",round(arpu,2),"Editable baseline"],
 ["Churn reduction (percentage points)",.02,"Hypothetical 2 percentage-point improvement"],
 ["Upgrade conversion",.05,"Hypothetical 5% conversion"],
 ["Upgrade uplift (INR)",150,"Hypothetical monthly bill uplift"],
 ["Customers retained","=B2*B4","Active customers x churn reduction"],
 ["Revenue retained (INR)","=B7*B3","Retained customers x ARPU"],
 ["Upgrade customers","=B2*B5","Active customers x upgrade conversion"],
 ["Upgrade revenue (INR)","=B9*B6","Upgrade customers x uplift"],
 ["Incremental monthly revenue (INR)","=B8+B10","Retention + upgrade benefit"],
 ["Projected monthly revenue (INR)","=B2*B3+B11","Baseline + incremental"]
]
for row in model_rows:model.append(row)
header(model)
for ws in wb.worksheets:
    for col in ws.columns:
        letter=col[0].column_letter
        ws.column_dimensions[letter].width=min(34,max(14,max(len(str(c.value or "")) for c in col[:100])+2))
wb.calculation.fullCalcOnLoad=True
wb.save(ROOT/"excel"/"AirFiber_Business_Model.xlsx")

# Word requirements document.
doc=Document()
doc.add_heading("JioAirFiber Growth & Customer Retention Analytics",0)
doc.add_paragraph("Business Requirements Document | Synthetic-data portfolio case study")
doc.add_paragraph("Disclaimer: This project uses synthetic data and is not based on Jio internal customer records.")
for heading, bullets in [
 ("Business context",["Explore customer retention, subscription revenue, service complaints and regional performance."]),
 ("Business problem",["Management needs a consolidated view of customer and revenue indicators to identify segments needing retention attention."]),
 ("Objectives",["Measure churn, active customers, monthly revenue and ARPU.","Compare churn by region, plan and complaint group.","Estimate hypothetical retention and upgrade scenario impact."]),
 ("Functional requirements",["Display customer, revenue, ARPU and churn KPIs.","Allow review of churn by region, plan and complaint group.","Allow editable assumptions in the revenue scenario model."]),
 ("Proposed product feature: Retention Intelligence",["Highlight customer segments with elevated complaints, network issues or short tenure.","Support filtering by region and subscription plan.","This is a conceptual feature proposal, not a claim about an existing Jio system."]),
 ("Success metrics",["Churn rate","Monthly recurring revenue","ARPU","Complaint rate","Upgrade conversion"]),
 ("Limitations",["Synthetic data is not actual Jio performance or a forecast.","Statistical association does not establish causation.","Validate all recommendations with approved operational data before implementation."])
]:
    doc.add_heading(heading,level=1)
    for b in bullets:doc.add_paragraph(b,style="List Bullet")
doc.save(ROOT/"documentation"/"Business_Requirements.docx")

# Management presentation.
prs=Presentation()
s=prs.slides.add_slide(prs.slide_layouts[0])
s.shapes.title.text="JioAirFiber Growth & Customer Retention Analytics"
s.placeholders[1].text="Synthetic-data portfolio case study | Business Analyst"
slide_data=[
 ("Business problem",["Understand churn, complaints, ARPU and regional performance.","Use synthetic data for a reproducible portfolio demonstration."]),
 ("Sample findings",[f"Records analysed: {len(df):,}",f"Sample churn rate: {churn_rate:.1%}",f"Active monthly revenue: INR {revenue:,.0f}",f"ARPU proxy: INR {arpu:,.2f}"]),
 ("Statistical investigation",[f"Chi-square p-value: {p_value:.4f}","A significant association is not proof of causation."]),
 ("Proposed product feature",["Retention Intelligence dashboard module.","Filter by region, plan, tenure and complaint group.","Prioritise customer support using transparent business rules."]),
 ("Recommendations",["Review segments with elevated churn in the sample.","Validate data definitions and operational causes.","Pilot interventions and measure retention outcomes."])
]
for title,bullets in slide_data:
    s=prs.slides.add_slide(prs.slide_layouts[1]);s.shapes.title.text=title
    tf=s.placeholders[1].text_frame;tf.clear()
    for j,b in enumerate(bullets):
        p=tf.paragraphs[0] if j==0 else tf.add_paragraph()
        p.text=b;p.font.size=Pt(22)
prs.save(ROOT/"documentation"/"Management_Presentation.pptx")

summary=f"""SYNTHETIC DATA PROJECT SUMMARY
Customers: {len(df)}
Active customers: {len(active)}
Churn rate: {churn_rate:.2%}
Active monthly revenue INR: {revenue:,.0f}
ARPU proxy INR: {arpu:,.2f}
Chi-square p-value: {p_value:.6f}

Interpretation: Review complaint-group churn rates and the chi-square p-value together.
Association does not prove complaints cause churn. This is synthetic data, not Jio reporting.
"""
(ROOT/"output"/"analysis_summary.txt").write_text(summary,encoding="utf-8")
macro = """Attribute VB_Name = "RefreshReport"
Option Explicit

Sub Refresh_Report()
    ThisWorkbook.RefreshAll
    Application.CalculateFull
    With ThisWorkbook.Worksheets("Dashboard")
        .Range("A12").Value = "Last refreshed"
        .Range("B12").Value = Now
        .Range("B12").NumberFormat = "dd-mmm-yyyy hh:mm"
    End With
    MsgBox "Report refresh completed.", vbInformation, "JioAirFiber Analytics"
End Sub
"""
(ROOT/"excel"/"Refresh_Report.bas").write_text(macro,encoding="utf-8")
print("Build completed.")
print(summary)
