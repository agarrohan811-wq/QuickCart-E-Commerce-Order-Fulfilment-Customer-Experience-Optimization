# QuickCart Business Analysis Portfolio

**Document purpose:** Navigate and reproduce the complete simulated consulting engagement.  
**Project:** QuickCart - E-Commerce Order Fulfilment & Customer Experience Optimization  
**Owner:** Junior Business Analyst  
**Version:** 1.0  
**Status:** Complete  
**Date:** 2026-12-09

---


## Project summary

QuickCart is a fictional mid-sized e-commerce company. This portfolio analyses order fulfilment and customer experience using the management-provided baseline and a separate reproducible synthetic dataset.

## Management baseline

| Metric | Baseline |
|---|---:|
| Monthly orders | 1,000 |
| Late deliveries | 18% |
| Pre-dispatch cancellations | 9% |
| Order-status support enquiries | 14% |
| 90-day repeat purchase rate | 22% |

These values are provided scenario information, not independently verified facts.

## Folder guide

- `01_Project_Initiation` - charter, scope, objectives and business case
- `02_Stakeholder_Analysis` - stakeholder, RACI and elicitation plans
- `03_Requirements_Engineering` - BRD, FRD, NFRs, stories and traceability
- `04_Process_Analysis` - AS-IS/TO-BE process and root-cause analysis
- `05_Data_and_Business_Analysis` - synthetic data, KPI and analytics
- `06_Solution_Design` - options, feasibility and roadmap
- `07_Risk_and_Governance` - risk register and change plan
- `08_Final_Deliverables` - management report, presentation and closure
- `09_Portfolio` - case study and interview materials
- `10_Assets` - diagrams, charts and exports

## Open the deliverables

- Markdown: VS Code, GitHub or any Markdown editor
- `.xlsx`: Microsoft Excel or LibreOffice Calc
- `.pptx`: Microsoft PowerPoint or LibreOffice Impress
- `.mmd`: Mermaid-compatible renderer
- `.drawio`: diagrams.net/draw.io desktop or web

## Reproduce the analysis

```powershell
cd "A:\Py Projects\QucikCart"
python generate_quickcart_project.py
python 05_Data_and_Business_Analysis\Data_Analysis.py
```
