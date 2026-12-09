# Business Insights

**Document purpose:** Interpret synthetic findings without overstating evidence.  
**Project:** QuickCart - E-Commerce Order Fulfilment & Customer Experience Optimization  
**Owner:** Junior Business Analyst  
**Version:** 1.0  
**Status:** Complete  
**Date:** 2026-12-09

---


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
