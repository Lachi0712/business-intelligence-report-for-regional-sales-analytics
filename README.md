# Business Intelligence Report for Regional Sales Analytics

## Table of Contents
1. [Project Overview] 
2. [Dataset / Data Sources] 
3. [Technologies & Languages Used]
4. [Structure of the Repository] 
5. [How Each Component Works] 
6. [How to Run / Use the Project]
7. [DAX / Power BI Formulas] 
8. [Macros & Automation]
9. [Potential Improvements & Next Steps] 
10. [Contact / License]

---

## Project Overview
This project is a **Business Intelligence (BI) reporting system** designed for analyzing **regional sales performance**.  
It extracts sales data, processes it into KPIs, and generates automated dashboards and PowerPoint reports.  

The main goal is to help stakeholders identify:
- Regional performance trends  
- Variances against targets  
- Growth opportunities  

---

## Dataset / Data Sources
- **SAP Data Extraction**:  
  Raw transactional or summary sales data pulled directly from SAP using SQL scripts.  
- **Additional Data Assets**:  
  Historical data and outputs from dashboards and macros.  

The SQL script (`sap_data_extraction.sql`) is used to query and filter relevant sales attributes such as:
- Region  
- Product categories  
- Time frames  
- Sales amount & units  

---

## Technologies & Languages Used
- **VBA (Visual Basic for Applications)** → For automating Excel dashboards and PowerPoint exports.  
- **Python** → For orchestration, automation, and handling workflows.  
- **SQL** → For extracting sales data from SAP.  
- **Power BI (DAX)** → For creating interactive dashboards and advanced metrics.  

---

## Structure of the Repository
| File/Folder | Purpose |
|-------------|---------|
| `data/` | Contains data files or sample outputs for dashboards/reports. |
| `auto_report_generator.bas` | VBA macro to automatically generate Excel or PowerPoint reports. |
| `kpi_dashboard_macros.bas` | VBA macros for creating or refreshing KPI dashboards. |
| `ppt_export_macro.bas` | VBA macro to export dashboards or reports into PowerPoint. |
| `bi_automation.py` | Python script to orchestrate tasks like data refresh, macros, and report generation. |
| `powerbi_dax_formulas.txt.txt` | Contains DAX measures and formulas used in Power BI dashboards. |
| `sap_data_extraction.sql` | SQL script to extract raw sales data from SAP. |

---

## How Each Component Works
1. **Data Extraction**  
   - Run `sap_data_extraction.sql` to fetch updated sales data.  
   - Export data into a format consumable by Excel/Power BI (CSV, XLSX).  

2. **Dashboards**  
   - Use `kpi_dashboard_macros.bas` inside Excel to refresh KPI dashboards.  
   - Apply `powerbi_dax_formulas.txt.txt` in Power BI to build advanced metrics and dashboards.  

3. **Report Generation**  
   - Run `auto_report_generator.bas` to create standardized reports.  
   - Use `ppt_export_macro.bas` to export outputs directly into PowerPoint.  

4. **Automation**  
   - Run `bi_automation.py` to chain together SQL extraction, macro execution, and report exports.  
   - Can be scheduled with Windows Task Scheduler or cron for automated daily/weekly reporting.  

---

## How to Run / Use the Project
1. **Setup**  
   - Install Excel (with macros enabled), PowerPoint, Python, and Power BI.  
   - Ensure access to SAP for running `sap_data_extraction.sql`.  

2. **Extract Data**  
   ```bash
   -- Run inside SAP/SQL client
   :r sap_data_extraction.sql
   Save the results as sales_data.csv or Excel for further processing.

3. **Run Dashboards**
   -Open Excel file with kpi_dashboard_macros.bas attached.
   -Enable macros and refresh the dashboard.

4. **Generate Reports**

   -Run auto_report_generator.bas to build reports.
   -Export dashboards to PowerPoint using ppt_export_macro.bas.

5. **Full Automation**
   --python bi_automation.py
   This executes the full workflow: extract → refresh → export.
   
