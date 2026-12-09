# Data Dictionary

**Document purpose:** Document every synthetic dataset column.  
**Project:** QuickCart - E-Commerce Order Fulfilment & Customer Experience Optimization  
**Owner:** Junior Business Analyst  
**Version:** 1.0  
**Status:** Complete  
**Date:** 2026-12-09

---


| Column | Type | Description | Constraints |
|---|---|---|---|
| Order_ID | String | Unique simulated order identifier | QC-00001 to QC-01000 |
| Customer_ID | String | Simulated customer identifier | No real personal data |
| Order_Date | Date | Order created | YYYY-MM-DD |
| Product_Category | String | Product family | Four categories |
| Order_Value | Decimal | Simulated order value | Positive value |
| Payment_Status | String | Simulated payment state | Paid/Pending/Failed |
| Inventory_Status | String | Simulated inventory state | Available/Limited/Unavailable |
| Processing_Date | Date or blank | Start or processing date | Blank for cancellation |
| Dispatch_Date | Date or blank | Dispatch date | No earlier than processing |
| Expected_Delivery_Date | Date or blank | Promised delivery date | After dispatch |
| Actual_Delivery_Date | Date or blank | Simulated actual delivery | No earlier than dispatch |
| Order_Status | String | Lifecycle state | Cancelled/In Fulfilment/Delivered |
| Cancellation_Status | Yes/No | Pre-dispatch cancellation indicator | Yes only before dispatch |
| Delivery_Status | String | Delivery outcome | On Time/Late/Not Applicable |
| Support_Enquiry | Yes/No | Illustrative enquiry indicator | Independent of actual ticket data |
| Customer_Returning_Status | Yes/No | Illustrative repeat indicator | Not 90-day verified data |

**Dataset disclaimer:** This is synthetic generated data, not actual QuickCart transaction data.
