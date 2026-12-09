from pathlib import Path
from datetime import date, timedelta
import csv, random
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.chart import BarChart, Reference
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
import matplotlib.pyplot as plt

ROOT = Path(__file__).resolve().parent
AS_OF = "2026-12-09"

FOLDERS = [
    "01_Project_Initiation","02_Stakeholder_Analysis","03_Requirements_Engineering",
    "04_Process_Analysis","05_Data_and_Business_Analysis","06_Solution_Design",
    "07_Risk_and_Governance","08_Final_Deliverables","09_Portfolio",
    "10_Assets/diagrams","10_Assets/charts","10_Assets/exports"
]
for folder in FOLDERS:
    (ROOT / folder).mkdir(parents=True, exist_ok=True)

def write(path, text):
    p = ROOT / path
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(text.strip() + "\n", encoding="utf-8")

def md_header(title, purpose="", owner="Junior Business Analyst"):
    return f"""# {title}

**Document purpose:** {purpose or "Provide a professional project deliverable."}  
**Project:** QuickCart - E-Commerce Order Fulfilment & Customer Experience Optimization  
**Owner:** {owner}  
**Version:** 1.0  
**Status:** Complete  
**Date:** {AS_OF}

---

"""

def xlsx(path, sheets):
    wb = Workbook()
    wb.remove(wb.active)
    for name, spec in sheets.items():
        if isinstance(spec, tuple):
            headers, rows = spec
        else:
            headers, rows = spec[0], spec[1:]
        ws = wb.create_sheet(name)
        ws.append(headers)
        for row in rows:
            ws.append(row)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        widths = []
        for i, h in enumerate(headers, 1):
            width = max(len(str(h)), *(len(str(r[i-1])) if i <= len(r) else 0 for r in rows[:100]))
            widths.append(min(max(width + 2, 12), 42))
            ws.column_dimensions[chr(64+i)].width = widths[-1]
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="17365D")
            c.alignment = Alignment(horizontal="center", vertical="center")
        if len(rows):
            ref = f"A1:{chr(64+len(headers))}{len(rows)+1}"
            tab = Table(displayName="QC_" + name.replace(" ", "_")[:20], ref=ref)
            tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
            ws.add_table(tab)
        ws.sheet_view.showGridLines = False
    wb.save(ROOT / path)

# README and overview
write("README.md", md_header("QuickCart Business Analysis Portfolio",
"""Navigate and reproduce the complete simulated consulting engagement.""") + """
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
cd "A:\\Py Projects\\QucikCart"
python generate_quickcart_project.py
python 05_Data_and_Business_Analysis\\Data_Analysis.py
```
""")

write("PROJECT_OVERVIEW.md", md_header("Project Overview") + """
## Purpose
Improve visibility and control across order fulfilment while strengthening customer communication and repeat purchase potential.

## Scope
The project covers order validation, inventory availability, warehouse processing, dispatch, delivery updates, exception handling and customer status enquiries. It does not redesign marketing, pricing or the entire platform.

## Evidence hierarchy
1. **Confirmed scenario information:** management-reported baseline in this brief.
2. **Simulated analytical evidence:** reproducible synthetic dataset.
3. **Assumptions:** clearly labelled process hypotheses requiring validation.
4. **Proposed targets:** recommendations subject to management approval.

## Main deliverables
Business case, stakeholder plan, requirements, process models, root-cause analysis, synthetic analytics, solution options, implementation roadmap, risks, executive report and presentation.
""")
write("PROJECT_CHANGELOG.md", md_header("Project Changelog") + """
| Version | Date | Summary |
|---|---|---|
| 1.0 | 2026-12-09 | Initial complete portfolio release. |
""")

# Initiation documents
init_docs = {
"Executive_Summary.md":("Executive Summary","Summarise the engagement and recommended direction."),
"Business_Case.md":("Business Case","Define need, benefits, costs and justification."),
"Problem_Statement.md":("Problem Statement","Define the operational and customer problem."),
"Project_Charter.md":("Project Charter","Define authority, scope, governance and success."),
"Business_Objectives.md":("Business Objectives","Establish SMART outcomes."),
"Project_Scope.md":("Project Scope","State inclusions and exclusions."),
"Assumptions_and_Constraints.md":("Assumptions and Constraints","Separate facts from hypotheses and limits."),
"Project_Success_Criteria.md":("Project Success Criteria","Define measurable acceptance and limitations.")
}
for fn,(title,purpose) in init_docs.items():
    body = f"""## Executive view
The engagement addresses late deliveries, cancellations, support demand and repeat-purchase decline. The 18%, 9%, 14% and 22% figures are management-reported baseline values.

## Objectives
- Establish one governed fulfilment performance view.
- Identify and prioritise operational exceptions.
- Improve proactive customer communication.
- Improve requirement traceability and process ownership.

## Scope and governance
Project scope is limited to order fulfilment, tracking and operational exception management. Final targets and benefits are subject to management approval.

## Recommended outcome
Use automated tracking and notification as the foundation, with centralized monitoring and exception alerts in a phased implementation.

## Project success criteria
- All required deliverables produced and internally consistent.
- Requirements, process improvements and KPIs traceable.
- Synthetic analysis repeatable with seed 2026.
- No conclusion presented as fact without evidence.
"""
    write("01_Project_Initiation/"+fn, md_header(title,purpose)+body)

# Stakeholder workbook and docs
stakeholders = [
["SH-001","Business Owner","Owns outcomes","Strategic benefit","High","High","Benefits and approvals","Executive review","Approve and sponsor"],
["SH-002","Operations Manager","Owns fulfilment","Efficiency","High","High","Daily performance","Dashboard/weekly review","Engage closely"],
["SH-003","Warehouse Manager","Controls processing","Capacity and accuracy","High","High","Exceptions and inventory","Operations meeting","Engage closely"],
["SH-004","Customer Support Manager","Owns support demand","Fewer enquiries","High","Medium","Status visibility","Weekly review","Consult"],
["SH-005","Support Representative","Uses status tools","Quick answers","Medium","High","Case status","Demos/workshops","Consult"],
["SH-006","Delivery Partners","Update delivery status","Reliable handoffs","Medium","High","Milestones and SLAs","EDI/API review","Consult"],
["SH-007","Technology Team","Builds solution","Integration quality","High","High","Architecture and backlog","Sprint reviews","Engage closely"],
["SH-008","Customers","Receives updates","Timely delivery","Low","High","Notifications and tracking","Research/channel analysis","Involve"],
["SH-009","Business Analyst","Analyzes and governs requirements","Traceability","High","High","Requirements and evidence","All ceremonies","Lead"],
["SH-010","Project Manager","Controls plan","Delivery confidence","High","Medium","Progress and risks","Weekly governance","Partner"]
]
xlsx("02_Stakeholder_Analysis/Stakeholder_Register.xlsx",{"Stakeholders":[
["Stakeholder ID","Name/Role","Responsibilities","Interests","Influence","Impact","Information required","Communication method","Engagement strategy"],*stakeholders]})

raci_headers=["Activity","Business Owner","Operations Manager","Warehouse Manager","Support Manager","Support Team","Delivery Partner","Technology","Customer","BA","PM"]
raci_rows=[
["As-Is assessment","A","R","R","C","C","C","C","I","R","C"],
["Requirements approval","A","C","C","C","C","C","C","I","R","C"],
["Process redesign","C","A","R","C","C","C","C","I","R","C"],
["Solution build","I","C","C","C","C","C","A/R","I","C","C"],
["Testing","I","A","C","C","C","C","R","I","R","C"],
["Rollout","A","R","R","R","R","C","R","I","C","R"],
["Benefits tracking","A","R","C","C","I","C","C","I","R","C"]]
xlsx("02_Stakeholder_Analysis/RACI_Matrix.xlsx",{"RACI":[raci_headers,*raci_rows]})

write("02_Stakeholder_Analysis/Stakeholder_Analysis.md",md_header("Stakeholder Analysis","Map influence, impact and engagement.")+"""
All stakeholder roles are simulated. No individual or interview is claimed.

## Power-interest guidance
- **Manage closely:** Business Owner, Operations Manager, Warehouse Manager, Technology Team.
- **Keep satisfied:** Project Manager and Delivery Partners.
- **Keep informed:** Customer Support Manager and Representatives.
- **Monitor:** Customers, using aggregated and ethical research methods.

## Evidence needed
The power-interest classifications are proposed. Influence and impact should be validated through workshops.
""")
write("02_Stakeholder_Analysis/Stakeholder_Communication_Plan.md",md_header("Stakeholder Communication Plan")+"""
| Audience | Purpose | Method | Frequency | Owner |
|---|---|---|---|---|
| Business Owner | Decisions and benefits | Executive review | Fortnightly | BA/PM |
| Operations/Warehouse | Process and exceptions | Working session | Weekly | BA |
| Technology | Backlog and dependencies | Sprint ceremony | Weekly | PM/BA |
| Support | Use cases and readiness | Workshop | Biweekly | BA |
| Delivery Partners | Status integration | Review | Monthly | Operations |
| Customers | Service updates | UX survey/pilot | Pilot phases | Product/Support |
""")
write("02_Stakeholder_Analysis/Requirement_Elicitation_Plan.md",md_header("Requirement Elicitation Plan")+"""
## Methods
Stakeholder workshops, process observation, document review, support ticket analysis, KPI review and prototype walkthroughs.

## Proposed interview prompts
- What event makes an order late or at risk?
- Which systems hold authoritative inventory and delivery status?
- What information must support agents see?
- What cancellation reasons require different handling?
- What NFRs and compliance constraints apply?
- How should an exception be escalated?

These are prompts for future elicitation, not evidence of completed interviews.
""")

# Requirements
br = [
["BR-001","Provide end-to-end fulfilment visibility","Must","Management lacks operational visibility.","Management baseline","Dashboard acceptance criteria"],
["BR-002","Reduce preventable pre-dispatch cancellations","Should","Cancellations are at 9%.","Management baseline","Cancellation report and alert criteria"],
["BR-003","Reduce avoidable status enquiries","Should","Status enquiries are 14%.","Management baseline","Proactive notification acceptance"],
["BR-004","Improve repeat purchase confidence","Could","Repeat purchases are 22%.","Management baseline","Customer communication measure"],
["BR-005","Improve exception management","Must","Operations needs faster intervention.","Simulated hypothesis","Exception alert criteria"]]
fr = [
["FR-001","Maintain an order milestone timeline","Must","Supports customer tracking.","BR-001","Timeline shows current valid status"],
["FR-002","Send proactive status notifications","Must","Reduces status enquiries.","BR-003","Notifications at defined milestones"],
["FR-003","Validate inventory before confirmation","Must","Reduces avoidable cancellations.","BR-002","Unavailable inventory is flagged"],
["FR-004","Identify high-risk orders","Must","Supports exception intervention.","BR-001","Risk threshold produces alert"],
["FR-005","Let support search order status","Should","Improves service response.","BR-003","Authorized agent can see status"],
["FR-006","Report daily fulfilment KPIs","Must","Supports management visibility.","BR-001","Daily KPI report available"],
["FR-007","Capture and route exception ownership","Should","Clarifies escalation.","BR-005","Unresolved alert assigned"],
["FR-008","Record delivery status updates","Must","Maintains tracking accuracy.","BR-001","Delivery milestone timestamped"]]
nfr = [
["NFR-001","Display critical status updates within 60 seconds under normal load","Should","Timely customer information","Proposed NFR","Performance test passes"],
["NFR-002","Support 99.5% monthly availability","Could","Service continuity","Proposed NFR","Monthly uptime report"],
["NFR-003","Protect customer and operational data","Must","Security responsibility","Compliance hypothesis","Approved controls verified"],
["NFR-004","Support projected peak order volume","Should","Scalable growth","Capacity assumption","Load test passes"],
["NFR-005","Use accessible, understandable status language","Should","Customer usability","Proposed NFR","Usability review passes"],
["NFR-006","Maintain accurate, timestamped status transitions","Must","Prevents conflicting updates","Data integrity assumption","Audit test passes"]]

write("03_Requirements_Engineering/Business_Requirements_Document.md",md_header("Business Requirements Document","BRD for QuickCart fulfilment improvement.")+"""
## Executive summary
QuickCart seeks to improve fulfilment visibility and customer communication. This BRD documents proposed business requirements and not an implemented system.

## Business background
Management reports late deliveries (18%), pre-dispatch cancellations (9%), status enquiries (14%) and 90-day repeat purchases (22%).

## Current situation
The AS-IS process is partly unknown and the process model uses labelled assumptions. The most important evidence gap is the exact sequence and system ownership.

## Business requirements
| ID | Description | Priority | Justification | Source | Acceptance |
|---|---|---|---|---|---|
"""+"\n".join("| "+" | ".join(r)+" |" for r in br)+"""

## Constraints and assumptions
- The existing baseline is not redefined.
- Synthetic data is illustrative only.
- Any target or cost estimate requires approval.
- Privacy and data-retention requirements require validation.

## Approval
Business Owner approves scope and benefits; Operations Manager approves process; Technology Team validates feasibility; PM manages delivery.
""")

write("03_Requirements_Engineering/Functional_Requirements.md",md_header("Functional Requirements")+"""
| ID | Description | Priority | Justification | Source | Acceptance criteria |
|---|---|---|---|---|---|
"""+"\n".join("| "+" | ".join(r)+" |" for r in fr)+"""

## Notes
Requirements are proposed and must be validated through workshops and technical analysis.
""")
write("03_Requirements_Engineering/Non_Functional_Requirements.md",md_header("Non-Functional Requirements")+"""
| ID | Requirement | Priority | Justification | Source | Acceptance criteria |
|---|---|---|---|---|---|
"""+"\n".join("| "+" | ".join(r)+" |" for r in nfr)+"""

## Quality gates
Each NFR needs an agreed test method, environment, acceptance threshold and owner before implementation.
""")
write("03_Requirements_Engineering/Requirement_Gathering_Questions.md",md_header("Requirement Gathering Questions")+"""
## Operations
1. What are the authoritative stages of an order?
2. Where do exceptions occur?
3. Which fields indicate an at-risk dispatch?

## Technology
1. How can carrier, inventory and order systems exchange status?
2. What uptime and security controls apply?
3. How are duplicate or conflicting updates resolved?

## Customers and support
1. Which notifications reduce confusion?
2. What status language is understood?
3. What data may support representatives access?
""")

stories=[
["US-001","As an Operations Manager, I want a dashboard of fulfilment milestones, so that I can identify delays.","Given 1,000 orders exist, When the dashboard loads, Then daily KPIs and exceptions are visible.","BR-001","FR-006","KPI-001"],
["US-002","As a customer, I want timely status notifications, so that I know where my order is.","Given an eligible milestone occurs, When status changes, Then one accurate notification is sent.","BR-003","FR-002","KPI-004"],
["US-003","As a Warehouse Manager, I want inventory checks, so that unavailable stock is not confirmed incorrectly.","Given stock is insufficient, When payment is complete, Then the order is flagged and routed for resolution.","BR-002","FR-003","KPI-003"],
["US-004","As a Support Representative, I want visible order status, so that I can answer enquiries faster.","Given an authorized request, When an order is searched, Then current status and event history are displayed.","BR-003","FR-005","KPI-004"],
["US-005","As an Operations Manager, I want exception alerts, so that at-risk orders receive intervention.","Given an order meets an approved risk rule, When an alert is raised, Then an owner and due action are assigned.","BR-005","FR-004,FR-007","KPI-008"]]
write("03_Requirements_Engineering/User_Stories.md",md_header("User Stories")+"""
| ID | Story | Acceptance Criteria | BR | FR | KPI |
|---|---|---|---|---|---|
"""+"\n".join("| "+" | ".join(r)+" |" for r in stories))
write("03_Requirements_Engineering/Acceptance_Criteria.md",md_header("Acceptance Criteria")+"""
## AC-001 / US-001
- **Given** valid order records are available
- **When** the operations dashboard refreshes
- **Then** processing, dispatch and delivery metrics are shown
- **And** source timestamps are visible

## AC-002 / US-002
- **Given** an order status milestone changes
- **When** the notification rule is evaluated
- **Then** the customer receives one approved-channel notification
- **And** delivery failure is logged

## AC-003 / US-003
- **Given** inventory is insufficient
- **When** inventory validation runs
- **Then** the order is not released for fulfilment
- **And** an exception is created for resolution

## AC-004 / US-004
- **Given** an authorized support representative searches an order
- **When** the order exists
- **Then** milestones and exceptions are visible
- **And** a restricted-data view is maintained

## AC-005 / US-005
- **Given** an approved alert rule is met
- **When** the monitoring process evaluates it
- **Then** an owner is assigned within the approved SLA
""")

rtm=[
["BR-001","FR-001, FR-004, FR-006","US-001","AC-001","Integrated monitoring solution","KPI-001, KPI-006, KPI-007"],
["BR-002","FR-003","US-003","AC-003","Inventory validation","KPI-003"],
["BR-003","FR-002, FR-005","US-002, US-004","AC-002, AC-004","Notifications and support view","KPI-004"],
["BR-004","FR-002, FR-008","US-002","AC-002","Customer updates","KPI-005"],
["BR-005","FR-004, FR-007","US-005","AC-005","Exception alerts","KPI-008"]]
xlsx("03_Requirements_Engineering/Requirements_Traceability_Matrix.xlsx",{"RTM":[
["Business Requirement","Functional Requirement","User Story","Acceptance Criteria","Proposed Solution","KPI"],*rtm]})

# Process docs and diagrams
asis = """flowchart TD
    A([Start]) --> B[Customer places order]
    B --> C[Order validation - assumption]
    C --> D[Payment confirmation]
    D --> E[Inventory verification - assumption]
    E --> F{Inventory available?}
    F -- No --> G[Cancellation or exception handling]
    F -- Yes --> H[Warehouse processing]
    H --> I[Dispatch]
    I --> J[In transit]
    J --> K{Delivered by expected date?}
    K -- Yes --> L[Delivery completed]
    K -- No --> M[Late delivery exception - assumption]
    M --> N[Customer support enquiry]
    N --> O[Manual status update]
    O --> P([End])
    G --> P
    L --> P
"""
tobe = """flowchart TD
    A([Start]) --> B[Customer places validated order]
    B --> C[Payment and inventory validation]
    C --> D{Available and paid?}
    D -- No --> E[Exception workflow with customer option]
    D -- Yes --> F[Warehouse work queue]
    F --> G[Dispatch with tracking ID]
    G --> H[Status service receives milestones]
    H --> I{At-risk rule met?}
    I -- Yes --> J[Alert owner and escalation]
    I -- No --> K[Continue tracking]
    J --> L[Resolution action]
    L --> K
    K --> M{Delivered?}
    M -- Yes --> N[Confirmation and feedback]
    M -- No, predicted late --> O[Proactive customer notification]
    O --> P[Escalate if unresolved]
    P --> M
    N --> Q([End])
    E --> Q
"""
write("04_Process_Analysis/AS_IS_Process.mmd",asis)
write("04_Process_Analysis/TO_BE_Process.mmd",tobe)

def drawio(title, code):
    # Editable, minimal mxGraph XML
    nodes=[]; y=40
    lines=[l.strip() for l in code.splitlines() if l.strip() and not l.startswith("flowchart")]
    for i,l in enumerate(lines[:20]):
        label=l.replace("&","&amp;").replace("<","&lt;").replace(">","&gt;")
        nodes.append(f'<mxCell id="{i+2}" value="{label[:80]}" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#17365D;" vertex="1" parent="1"><mxGeometry x="{80+(i%2)*220}" y="{y+i*45}" width="180" height="32" as="geometry"/></mxCell>')
    return f'''<mxfile host="app.diagrams.net"><diagram name="{title}"><mxGraphModel dx="1422" dy="827" grid="1" gridSize="10" page="1" pageWidth="850" pageHeight="1100"><root><mxCell id="0"/><mxCell id="1" parent="0"/>{''.join(nodes)}</root></mxGraphModel></diagram></mxfile>'''
write("04_Process_Analysis/AS_IS_Process.drawio",drawio("AS-IS Process",asis))
write("04_Process_Analysis/TO_BE_Process.drawio",drawio("TO-BE Process",tobe))

write("04_Process_Analysis/Current_State_AS_IS.md",md_header("Current-State AS-IS Process")+"""
## Confirmed information
Customers place orders and QuickCart reports late deliveries, cancellations, support enquiries and lower repeat purchases.

## Simulated process assumptions
The exact validation sequence, inventory system, warehouse handoffs and carrier integration are unknown. The Mermaid and Draw.io diagrams are a proposed process model requiring validation.

## Major assumptions
- Orders may be manually or automatically validated.
- Inventory is checked before warehouse processing.
- Customer support may manually retrieve delivery status.
- Exceptions are escalated inconsistently.
""")
write("04_Process_Analysis/Proposed_State_TO_BE.md",md_header("Proposed-State TO-BE Process")+"""
## Improvements
1. Combined payment and inventory validation.
2. Central milestone timeline.
3. Automated customer notifications.
4. Rule-based exception alerts.
5. Named ownership and escalation.
6. Central KPI reporting.

## Process control
TO-BE is a proposed future workflow, not a description of approved implementation.
""")
write("04_Process_Analysis/Process_Bottleneck_Analysis.md",md_header("Process Bottleneck Analysis")+"""
| Likely bottleneck | Evidence | Validation method |
|---|---|---|
| Inventory verification | Hypothesis: stock uncertainty may drive cancellation | Compare cancellation reasons and inventory timestamps |
| Status visibility | 14% management-reported enquiry rate | Ticket sampling and system journey review |
| Late delivery intervention | 18% management-reported late-delivery rate | Carrier milestones and SLA review |
| Manual exception routing | Simulated process assumption | Observe exception queue and ownership |

No bottleneck is confirmed until evidence is collected.
""")
write("04_Process_Analysis/Root_Cause_Analysis.md",md_header("Root-Cause Analysis")+"""
## Confirmed scenario information
- 18% late deliveries
- 9% pre-dispatch cancellations
- 14% status enquiries
- 22% 90-day repeat purchase rate

## Hypotheses
| Cause family | Hypothesis | Validation evidence |
|---|---|---|
| Inventory | Stock records are stale or checks occur too late | Inventory vs order timestamp |
| Process | Exception ownership is unclear | Observation of queues and interviews |
| Technology | Carrier or order status data is delayed | API and timestamp audit |
| Logistics | Handoffs or carrier SLAs cause delay | Shipment milestone comparison |
| Communication | Customers receive no proactive updates | Notification logs and ticket review |
| Management | KPIs are not actionable or timely | KPI review and reporting interview |

These hypotheses are not established root causes.
""")
write("04_Process_Analysis/Five_Whys.md",md_header("Five Whys")+"""
## Late delivery example
1. Why is delivery late? Because dispatch or transit milestones indicate an exception.
2. Why was it not resolved sooner? Because no central alert may route it early.
3. Why was routing unavailable? Because ownership and exception data are not confirmed.
4. Why is data incomplete? Because systems and processes may lack integration.
5. Why may integration be absent? Because no requirement or approved monitoring solution is confirmed.

**Validation:** observe real records and carrier data before accepting this chain.

## Cancellation example
1. Why was an order cancelled? Reported reason is unknown.
2. Why did that reason occur? Potential inventory or payment cause.
3. Why was it detected late? Potential validation timing.
4. Why was detection late? System/process evidence is unavailable.
5. Why is evidence unavailable? The current process and data ownership require discovery.
""")
fish = """mindmap
  root((Operational Outcome))
    People
      Training
      Ownership
    Process
      Manual checks
      Escalation
    Technology
      Integration
      Status accuracy
    Inventory
      Availability
      Replenishment
    Logistics
      Carrier delays
      Handoff
    Communication
      Late updates
      Support visibility
    Management
      KPI access
      Governance
"""
write("04_Process_Analysis/Fishbone_Analysis.mmd",fish)
write("04_Process_Analysis/Fishbone_Analysis.drawio",drawio("Fishbone Analysis",fish))

# Dataset and analysis
random.seed(2026)
np.random.seed(2026)
categories=["Electronics","Fashion","Home Appliances","Everyday Products"]
N=1000
rows=[]
start=date(2026,1,1)
for i in range(1,N+1):
    order_date=start+timedelta(days=int(np.random.choice(range(180))))
    cat=random.choice(categories)
    value=round(float(np.random.lognormal(mean=4.4 if cat!="Electronics" else 5.0, sigma=0.55)),2)
    payment=np.random.choice(["Paid","Pending","Failed"],p=[0.91,0.06,0.03])
    inventory=np.random.choice(["Available","Limited","Unavailable"],p=[0.82,0.12,0.06])
    canceled=payment=="Failed" or inventory=="Unavailable" or (inventory=="Limited" and random.random()<0.08)
    cancellation_status="Cancelled Before Dispatch" if canceled else ("Active" if payment=="Paid" else "Pending")
    processing_days=0 if canceled else int(np.random.choice([1,2,3,4],p=[0.25,0.45,0.22,0.08]))
    processing_date=order_date+timedelta(days=processing_days) if not canceled else None
    dispatch_date=processing_date+timedelta(days=int(np.random.choice([0,1,1,2],p=[0.15,0.45,0.25,0.15]))) if processing_date else None
    expected_delivery=dispatch_date+timedelta(days=int(np.random.choice([2,3,4,5,6],p=[0.15,0.30,0.30,0.20,0.05]))) if dispatch_date else None
    actual_delivery=None
    if expected_delivery:
        actual_delivery=expected_delivery+timedelta(days=int(np.random.choice([0,0,0,1,2,3,5],p=[0.38,0.15,0.12,0.16,0.10,0.07,0.02])))
    delivery_status="Late" if actual_delivery and actual_delivery>expected_delivery else ("On Time" if actual_delivery else "Not Applicable")
    support=np.random.random()<0.14
    customer_id=f"CUST-{random.randint(1,780):04d}"
    repeated=np.random.random()<0.22
    order_status="Cancelled" if canceled else ("Delivered" if actual_delivery else "In Fulfilment")
    rows.append([
        f"QC-{i:05d}",customer_id,order_date.isoformat(),cat,value,payment,inventory,
        processing_date.isoformat() if processing_date else "",dispatch_date.isoformat() if dispatch_date else "",
        expected_delivery.isoformat() if expected_delivery else "",actual_delivery.isoformat() if actual_delivery else "",
        order_status,"Yes" if canceled else "No",delivery_status,"Yes" if support else "No","Yes" if repeated else "No"
    ])
headers=["Order_ID","Customer_ID","Order_Date","Product_Category","Order_Value","Payment_Status","Inventory_Status",
"Processing_Date","Dispatch_Date","Expected_Delivery_Date","Actual_Delivery_Date","Order_Status","Cancellation_Status","Delivery_Status","Support_Enquiry","Customer_Returning_Status"]
with open(ROOT/"05_Data_and_Business_Analysis/synthetic_orders.csv","w",newline="",encoding="utf-8") as f:
    w=csv.writer(f); w.writerow(headers); w.writerows(rows)

analysis_script = r'''from pathlib import Path
import pandas as pd
import matplotlib.pyplot as plt

HERE = Path(__file__).resolve().parent
PROJECT = HERE.parent
DATA = HERE / "synthetic_orders.csv"
CHARTS = PROJECT / "10_Assets" / "charts"
CHARTS.mkdir(parents=True, exist_ok=True)

df = pd.read_csv(DATA, parse_dates=["Order_Date","Processing_Date","Dispatch_Date","Expected_Delivery_Date","Actual_Delivery_Date"], dtype=str)
# Numeric and derived fields
df["Order_Value"] = pd.to_numeric(df["Order_Value"], errors="coerce")
df["Processing_Days"] = (pd.to_datetime(df["Processing_Date"], errors="coerce") - pd.to_datetime(df["Order_Date"], errors="coerce")).dt.days
df["Fulfilment_Cycle_Days"] = (pd.to_datetime(df["Actual_Delivery_Date"], errors="coerce") - pd.to_datetime(df["Order_Date"], errors="coerce")).dt.days

valid_deliveries = df["Delivery_Status"].isin(["On Time","Late"])
print("Illustrative synthetic dataset: 1000 records")
print("On-time rate:", round((df.loc[valid_deliveries,"Delivery_Status"].eq("On Time").mean()*100),2), "%")
print("Late delivery rate:", round((df.loc[valid_deliveries,"Delivery_Status"].eq("Late").mean()*100),2), "%")
print("Pre-dispatch cancellation rate:", round((df["Cancellation_Status"].eq("Yes").mean()*100),2), "%")
print("Support enquiry rate:", round((df["Support_Enquiry"].eq("Yes").mean()*100),2), "%")
print("Repeat purchase indicator:", round((df["Customer_Returning_Status"].eq("Yes").mean()*100),2), "%")

category = df.groupby("Product_Category").agg(Orders=("Order_ID","count"), Late_Rate=("Delivery_Status",lambda s: (s=="Late").mean()), Enquiries=("Support_Enquiry",lambda s:(s=="Yes").mean()), Cancellation_Rate=("Cancellation_Status",lambda s:(s=="Yes").mean()))
print(category.round(3).to_string())

plt.figure(figsize=(8,4))
df.loc[valid_deliveries,"Delivery_Status"].value_counts().plot(kind="bar",color=["#17365D","#D9534F"])
plt.title("Illustrative Delivery Performance"); plt.ylabel("Orders"); plt.tight_layout(); plt.savefig(CHARTS/"delivery_performance.png"); plt.close()

plt.figure(figsize=(8,4))
df["Cancellation_Status"].value_counts().plot(kind="bar",color=["#17365D","#D9534F"])
plt.title("Illustrative Cancellation Distribution"); plt.ylabel("Orders"); plt.tight_layout(); plt.savefig(CHARTS/"cancellation_distribution.png"); plt.close()

plt.figure(figsize=(8,4))
df["Support_Enquiry"].value_counts().plot(kind="bar",color=["#17365D","#D9534F"])
plt.title("Illustrative Support Enquiries"); plt.ylabel("Orders"); plt.tight_layout(); plt.savefig(CHARTS/"support_enquiries.png"); plt.close()

plt.figure(figsize=(8,4))
df["Customer_Returning_Status"].value_counts().plot(kind="bar",color=["#17365D","#D9534F"])
plt.title("Illustrative Repeat Purchase Indicators"); plt.ylabel("Orders"); plt.tight_layout(); plt.savefig(CHARTS/"repeat_purchase_indicator.png"); plt.close()

category["Late_Rate"].plot(kind="bar",figsize=(8,4),color="#17365D")
plt.title("Illustrative Late Rate by Category"); plt.ylabel("Proportion"); plt.tight_layout(); plt.savefig(CHARTS/"category_performance.png"); plt.close()

summary = pd.DataFrame([
["Management baseline","Late delivery rate","18%","Reported by management","Not directly comparable to synthetic delivery mix"],
["Management baseline","Pre-dispatch cancellation rate","9%","Reported by management","Synthetic rate may differ"],
["Management baseline","Status enquiry rate","14%","Reported by management","Synthetic rate may differ"],
["Management baseline","90-day repeat purchase rate","22%","Reported by management","Synthetic indicator is illustrative"]
],columns=["Evidence type","Metric","Value","Source","Limitation"])
summary.to_excel(HERE/"Baseline_Analysis.xlsx",index=False)
'''
write("05_Data_and_Business_Analysis/Data_Analysis.py",analysis_script)

data_dict=[
["Order_ID","String","Unique simulated order identifier","QC-00001 to QC-01000"],
["Customer_ID","String","Simulated customer identifier","No real personal data"],
["Order_Date","Date","Order created","YYYY-MM-DD"],
["Product_Category","String","Product family","Four categories"],
["Order_Value","Decimal","Simulated order value","Positive value"],
["Payment_Status","String","Simulated payment state","Paid/Pending/Failed"],
["Inventory_Status","String","Simulated inventory state","Available/Limited/Unavailable"],
["Processing_Date","Date or blank","Start or processing date","Blank for cancellation"],
["Dispatch_Date","Date or blank","Dispatch date","No earlier than processing"],
["Expected_Delivery_Date","Date or blank","Promised delivery date","After dispatch"],
["Actual_Delivery_Date","Date or blank","Simulated actual delivery","No earlier than dispatch"],
["Order_Status","String","Lifecycle state","Cancelled/In Fulfilment/Delivered"],
["Cancellation_Status","Yes/No","Pre-dispatch cancellation indicator","Yes only before dispatch"],
["Delivery_Status","String","Delivery outcome","On Time/Late/Not Applicable"],
["Support_Enquiry","Yes/No","Illustrative enquiry indicator","Independent of actual ticket data"],
["Customer_Returning_Status","Yes/No","Illustrative repeat indicator","Not 90-day verified data"]
]
xlsx("05_Data_and_Business_Analysis/Baseline_Analysis.xlsx",{"Baseline":[
["Evidence","Metric","Value","Source","Interpretation"],["Management baseline","Monthly orders","1,000","Management brief","Fixed baseline"],["Management baseline","Late deliveries","18%","Management brief","Not synthetic result"],["Management baseline","Pre-dispatch cancellations","9%","Management brief","Not synthetic result"],["Management baseline","Status enquiries","14%","Management brief","Not synthetic result"],["Management baseline","90-day repeat purchase rate","22%","Management brief","Not synthetic result"]]})

write("05_Data_and_Business_Analysis/Data_Dictionary.md",md_header("Data Dictionary","Document every synthetic dataset column.")+"""
| Column | Type | Description | Constraints |
|---|---|---|---|
"""+"\n".join("| "+" | ".join(r)+" |" for r in data_dict)+"""

**Dataset disclaimer:** This is synthetic generated data, not actual QuickCart transaction data.
""")

kpis=[
["KPI-001","On-time delivery rate","On-time delivered orders / delivered orders","Monthly","Orders and carrier milestones","Customer experience","Management not provided","<= 85% recommended pending approval","Operations"],
["KPI-002","Late delivery rate","Late delivered orders / delivered orders","Monthly","Orders and carrier milestones","Operational efficiency","18% management baseline","<= 15% recommended pending approval","Operations"],
["KPI-003","Pre-dispatch cancellation rate","Cancelled before dispatch / valid orders","Weekly","Order lifecycle","Waste and experience","9% management baseline","<= 7% recommended pending approval","Operations/Warehouse"],
["KPI-004","Order-status enquiry rate","Status enquiries / monthly orders","Monthly","Support tickets","Support demand","14% management baseline","<= 10% recommended pending approval","Support"],
["KPI-005","90-day repeat purchase rate","Customers purchasing again / eligible customers","Monthly","Customer and order data","Retention","22% management baseline",">= 25% recommended pending approval","Commercial/Customer"],
["KPI-006","Average order processing time","Average processing date minus order date","Daily","Order milestones","Speed","No management baseline","Propose <= 2 days pending approval","Warehouse"],
["KPI-007","Fulfilment cycle time","Average actual delivery minus order date","Monthly","Order and carrier milestones","End-to-end speed","No management baseline","Propose category-specific target","Operations"],
["KPI-008","Order exception rate","Orders in exception state / monthly orders","Weekly","Exception queue","Control","No management baseline","Propose <= 5% pending approval","Operations"]
]
write("05_Data_and_Business_Analysis/KPI_Definitions.md",md_header("KPI Definitions")+"""
| KPI | Name | Formula | Frequency | Source | Relevance | Baseline | Proposed target | Owner |
|---|---|---|---|---|---|---|---|---|
"""+"\n".join("| "+" | ".join(r)+" |" for r in kpis)+"""

**Target caution:** all targets are proposals only; management approval and current-system feasibility are required.
""")
xlsx("05_Data_and_Business_Analysis/KPI_Tracking_Framework.xlsx",{"KPI Tracking":[
["KPI ID","KPI Name","Baseline","Current","Proposed Target","Status","Owner","Frequency"],*[
[r[0],r[1],r[6],"TBD",r[7],"To Baseline",r[8],r[3]] for r in kpis]]})

write("05_Data_and_Business_Analysis/Business_Insights.md",md_header("Business Insights","Interpret synthetic findings without overstating evidence.")+"""
## Synthetic findings
Run `Data_Analysis.py` to calculate exact illustrative results. The script is seeded independently and does not force values to management baselines.

## Category analysis
The script reports orders, late rate, cancellation rate and enquiry rate by category. Differences should be treated as prompts for investigation, not confirmed operational findings.

## Limitations
- Data is synthetic.
- Customer repeat status is an indicator, not a 90-day fact.
- The 1,000 simulated orders span a limited period.
- There is no verified carrier, warehouse or support source.
- Root-cause conclusions require real process observation and records.

## Priority questions
1. Are cancellation reasons evenly distributed?
2. Do inventory-limited orders have more delays?
3. Which categories exceed fulfilment targets?
4. Do support enquiries cluster around carrier milestones?
""")

# Solution design
write("06_Solution_Design/Proposed_Solution.md",md_header("Proposed Solution")+"""
Recommend an integrated monitoring solution combining central order milestones, automated notifications, inventory validation and rule-based exceptions.

## Components
- Unified order timeline
- Status notification engine
- Operational dashboard
- Exception queue and ownership
- Delivery partner integration
- KPI reporting

## Why this option
It addresses operational visibility and customer communication while allowing phased implementation.
""")
write("06_Solution_Design/Solution_Options_Analysis.md",md_header("Solution Options Analysis")+"""
| Option | Business value | Complexity | Cost category | Operational impact | Feasibility | Key risk |
|---|---|---|---|---|---|---|
| A Manual process improvement | Medium | Low-Medium | Low | Local improvement | High | Process discipline |
| B Automated tracking and notifications | High | Medium | Medium | Strong customer impact | High | Integration quality |
| C Integrated monitoring and exception solution | High | Medium-High | Medium-High | Broad and measurable | Medium-High | Change and security |

**Recommendation:** Phase B first, then add C's exception and reporting capabilities. This reduces risk while creating reusable status foundations.
""")
write("06_Solution_Design/Feasibility_Analysis.md",md_header("Feasibility Analysis")+"""
- **Operational:** feasible if owners and escalation rules are confirmed.
- **Technical:** feasible only after API/data discovery.
- **Economic:** cost category requires management-approved estimate.
- **Schedule:** phased rollout can reduce disruption.
- **Organizational:** success depends on adoption and training.
- **Legal/security:** privacy, retention and access controls require validation.
""")
write("06_Solution_Design/Gap_Analysis.md",md_header("Gap Analysis")+"""
| Capability | AS-IS gap | TO-BE capability | Priority |
|---|---|---|---|
| Status visibility | Limited or unknown | Central timeline | Must |
| Inventory validation | Assumed manual or delayed | Automated pre-release check | Must |
| Notifications | Manual or inconsistent | Rule-driven updates | Must |
| Exception alerts | Not confirmed | Assigned alerts | Must |
| Reporting | Limited management visibility | Daily and weekly KPIs | Must |
| Support access | Potential manual lookup | Authorized status view | Should |
""")
write("06_Solution_Design/Implementation_Roadmap.md",md_header("Implementation Roadmap")+"""
## Phase 1 - Discover (4-6 weeks)
Validate process, data, integrations and approval requirements.

## Phase 2 - Pilot tracking (6-8 weeks)
Implement central status and notifications for a limited category or region.

## Phase 3 - Exceptions (6-10 weeks)
Add risk rules, alert queue, reporting and escalation.

## Phase 4 - Scale and optimize
Expand scope, tune rules and establish benefits governance.

Timing is illustrative and must be rebaselined after discovery.
""")
write("06_Solution_Design/Expected_Business_Impact.md",md_header("Expected Business Impact")+"""
No quantified benefits are committed. Potential effects include improved transparency, fewer avoidable status enquiries, earlier exception intervention and stronger customer confidence.

Benefits must be measured against approved baselines, with targets agreed before implementation.
""")

# Risk
risks=[
["R-001","Incomplete AS-IS process knowledge","Operational","Medium","High","12","Run workshops and process observation","Business Analyst","Open"],
["R-002","Carrier status integration unreliable","Technical","Medium","High","12","Use validation, retry and data-quality checks","Technology Lead","Open"],
["R-003","Project cost exceeds category","Financial","Medium","Medium","9","Stage-gate and approved estimate","Project Manager","Open"],
["R-004","Duplicate or conflicting updates","Technical","Medium","High","12","Event ordering and authoritative source rules","Technology Lead","Open"],
["R-005","Customer data exposed","Security","Low","High","8","Least privilege, encryption and privacy review","Security Lead","Open"],
["R-006","Employees resist new process","Implementation","Medium","Medium","9","Training, champions and pilot feedback","Operations Manager","Open"],
["R-007","Target metrics misinterpreted","Operational","Medium","Medium","9","Document formulas and data lineage","Business Analyst","Open"],
["R-008","Carrier partner cannot integrate on schedule","Dependency","Medium","High","12","Identify standards, fallback and escalation","Operations Manager","Open"]]
xlsx("07_Risk_and_Governance/Risk_Register.xlsx",{"Risk Register":[
["Risk ID","Risk description","Category","Probability","Impact","Risk score","Mitigation","Risk owner","Status"],*risks]})
write("07_Risk_and_Governance/Risk_Assessment.md",md_header("Risk Assessment")+"""
## Risk method
Risk score = probability category (Low=2, Medium=3, High=4) × impact category (Medium=3, High=4). This is a prioritisation method, not a statistical forecast.

## Key risks
Integration reliability, incomplete process knowledge, conflicting status, security and adoption require early validation.
""")
write("07_Risk_and_Governance/Dependencies.md",md_header("Dependencies")+"""
- Order, inventory and carrier data access
- Confirmed business process and KPI ownership
- Customer notification policy
- Security and privacy approval
- Delivery partner integration agreements
- Change capacity in operations and support
""")
write("07_Risk_and_Governance/Change_Management_Plan.md",md_header("Change Management Plan")+"""
## Readiness
Identify affected teams, required behaviours and training needs.

## Engagement
Use workshops, process champions and pilot feedback.

## Training
Train warehouse, support and operations users on new workflows and escalation.

## Adoption measures
Track role-based usage, exception closure, training completion and support-feedback themes. Targets require approval.
""")

# Final deliverables
write("08_Final_Deliverables/Management_Executive_Report.md",md_header("Management Executive Report","Concise management decision report.")+"""
## Executive summary
QuickCart faces measurable customer and operational challenges: 18% late deliveries, 9% pre-dispatch cancellations, 14% status enquiries and 22% repeat purchases. An integrated fulfilment monitoring capability is recommended, subject to discovery and approval.

## Business problem
Management lacks sufficient visibility and proactive intervention across order fulfilment. The exact AS-IS process must be validated.

## Objectives
Improve visibility, reduce preventable cancellations and status enquiries, and support repeat purchase confidence.

## Findings
The synthetic dataset is illustrative and separate from the management baseline. It must not be used to replace or contradict management figures.

## Root causes
Potential causes include inventory timing, unclear ownership, integration gaps, carrier handoffs and weak communication. These are hypotheses requiring validation.

## Recommended solution
Start with automated tracking and notifications, then integrate exception monitoring and KPI reporting.

## Roadmap
Discovery, pilot tracking, exception management, scale and optimization.

## Risks
Process knowledge, integration, security, cost, adoption and conflicting status data.

## Recommendations
1. Approve discovery and process observation.
2. Confirm KPI definitions and owners.
3. Validate data and system integration.
4. Run a limited category or region pilot.
5. Use stage gates before full rollout.
""")
write("08_Final_Deliverables/Business_Recommendations.md",md_header("Business Recommendations")+"""
1. Establish a single, governed order milestone model.
2. Add proactive milestone notifications.
3. Introduce inventory validation before fulfilment release.
4. Build exception queues with named owners.
5. Publish transparent fulfilment KPIs.
6. Pilot before enterprise rollout.
7. Treat targets and benefit estimates as proposed until approved.
""")
write("08_Final_Deliverables/Project_Closure_Report.md",md_header("Project Closure Report")+"""
## Closure status
The simulated engagement is complete for portfolio purposes. It includes design, analysis and proposed implementation artifacts.

## Acceptance
All required project categories are represented. No real company interviews or production implementation are claimed.

## Outstanding actions
- Conduct stakeholder interviews.
- Validate AS-IS process.
- Confirm integration and security architecture.
- Secure management approval for targets and investment.
""")

# Portfolio
write("09_Portfolio/Portfolio_Case_Study.md",md_header("Portfolio Case Study")+"""
## Overview
A simulated end-to-end Business Analysis engagement for QuickCart order fulfilment and customer experience.

## Role
Junior Business Analyst: elicitation planning, requirements, process modelling, analysis, solution evaluation and documentation.

## Tools
Python, pandas, openpyxl, python-pptx, Mermaid, draw.io and Markdown.

## Analysis
Baseline assessment, synthetic dataset generation, KPI design, stakeholder and RACI analysis, AS-IS/TO-BE design, traceability and risk management.

## Solution
Phased automation for tracking, notifications, inventory validation and exception monitoring.

## Recommendation
Pilot tracking and notification capabilities before expanding to integrated monitoring.

## Limitations
Fictional scenario, synthetic data and no real interviews or implementation.
""")
write("09_Portfolio/Resume_Project_Description.md",md_header("Resume Project Description")+"""
- Designed an end-to-end Business Analysis portfolio for QuickCart, covering stakeholder analysis, BRD/FRD, process models, risk and traceability.
- Built a reproducible synthetic order dataset and KPI framework to support fulfilment, cancellation and customer-experience analysis.
- Recommended a phased fulfilment monitoring solution and translated requirements into user stories and measurable acceptance criteria.
""")
write("09_Portfolio/LinkedIn_Project_Description.md",md_header("LinkedIn Project Description")+"""
Completed a simulated Business Analysis consulting project for QuickCart, analysing order fulfilment and customer experience. Produced a BRD, FRD, AS-IS/TO-BE processes, synthetic data analysis, KPI framework, solution options, implementation roadmap, risk register and executive presentation.

Tools: Python, pandas, openpyxl, python-pptx, Mermaid and draw.io.
""")
write("09_Portfolio/Interview_Preparation.md",md_header("Interview Preparation")+"""
## 60-second explanation
QuickCart was a fictional e-commerce fulfilment improvement project. I analysed management-reported baseline metrics, mapped stakeholders and process assumptions, produced requirements and traceability, created a reproducible synthetic dataset, compared solution options and recommended a phased integrated monitoring solution.

## 3-minute explanation
Start with the baseline problem, clarify the difference between reported management data and synthetic analysis, explain the AS-IS assumptions, describe elicitation and requirements, and finish with TO-BE controls, KPIs and risks.

## Common questions
1. How did you define the problem?
2. What is confirmed and what is assumed?
3. How did you gather requirements?
4. How did you distinguish BRs, FRs and NFRs?
5. What does the RTM demonstrate?
6. How did you model AS-IS?
7. How did you prevent impossible synthetic records?
8. How did you select the solution?
9. How do you validate root causes?
10. What KPIs did you define?
11. How did you define targets?
12. What is the biggest implementation risk?
13. How would you conduct a pilot?
14. How would you measure benefits?
15. How did you handle stakeholders?
16. What would you ask delivery partners?
17. How did you manage security?
18. What is the difference between cancellation and delivery metrics?
19. How would you close user stories?
20. What would you improve with real data?

## Difficult follow-ups
- **Which data is real?** None: all is simulated or management-reported scenario input.
- **Did you prove root causes?** No. The model contains hypotheses.
- **Did management approve targets?** No. Targets are proposals.
- **Did you interview stakeholders?** No. Stakeholder roles and interview prompts are simulated.
- **What is the main limitation?** Lack of real process, transaction and stakeholder evidence.
""")

# PPT generation
prs=Presentation()
prs.slide_width=Inches(13.333); prs.slide_height=Inches(7.5)
navy=RGBColor(23,54,93); gray=RGBColor(99,115,129); white=RGBColor(255,255,255)

slides=[
("QuickCart","E-Commerce Order Fulfilment & Customer Experience Optimization"),
("Executive Summary","Manage delays, cancellations and support demand with a phased visibility solution"),
("Company Background","Fictional mid-sized e-commerce company; electronics, fashion, home appliances and everyday products"),
("Business Problem","Delayed deliveries, cancellations, status enquiries, repeat-purchase decline and limited visibility"),
("Baseline Metrics","Late delivery 18% | Cancellation 9% | Status enquiries 14% | Repeat purchase 22%"),
("Stakeholder Analysis","Manage closely: owner, operations, warehouse and technology teams"),
("AS-IS Process","Customer order -> validation -> inventory -> warehouse -> dispatch -> delivery -> exceptions"),
("Root-Cause Investigation","Potential process, technology, inventory, logistics and communication hypotheses; validation required"),
("Key Analytical Findings","Synthetic dataset is illustrative; exact results differ from management baselines"),
("TO-BE Process","Milestone validation -> exception alerts -> proactive updates -> centralized reporting"),
("Recommended Solution","Phase tracking and notifications first, then integrated monitoring and exception management"),
("KPI Framework","Delivery, cancellation, enquiry, repeat purchase, processing, cycle time and exception KPIs"),
("Implementation Roadmap","Discover -> pilot tracking -> exception capability -> scale"),
("Risks and Expected Impact","Manage integration, adoption, security and data risks; benefits remain to be validated"),
("Final Recommendations","Approve discovery, validate processes and data, pilot, govern KPIs and scale by stage gate")
]
for idx,(title,content) in enumerate(slides,1):
    slide=prs.slides.add_slide(prs.slide_layouts[5])
    bg=slide.background.fill; bg.solid(); bg.fore_color.rgb=white
    shape=slide.shapes.add_shape(1,0,0,Inches(.18),prs.slide_height)
    shape.fill.solid(); shape.fill.fore_color.rgb=navy; shape.line.color.rgb=navy
    tb=slide.shapes.add_textbox(Inches(.65),Inches(.55),Inches(12),Inches(.8))
    p=tb.text_frame.paragraphs[0]; p.text=title; p.font.size=Pt(28); p.font.bold=True; p.font.color.rgb=navy
    c=slide.shapes.add_textbox(Inches(.75),Inches(1.65),Inches(11.7),Inches(4.7))
    p=c.text_frame.paragraphs[0]; p.text=content; p.font.size=Pt(20); p.font.color.rgb=gray
    foot=slide.shapes.add_textbox(Inches(.75),Inches(7.05),Inches(11.8),Inches(.25))
    p=foot.text_frame.paragraphs[0]; p.text=f"QuickCart | {idx:02d}"; p.font.size=Pt(9); p.font.color.rgb=gray; p.alignment=PP_ALIGN.RIGHT
prs.save(ROOT/"08_Final_Deliverables/Final_Presentation.pptx")

# Completion report created after validation
