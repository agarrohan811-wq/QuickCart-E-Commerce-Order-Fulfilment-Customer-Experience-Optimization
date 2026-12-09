# Acceptance Criteria

**Document purpose:** Provide a professional project deliverable.  
**Project:** QuickCart - E-Commerce Order Fulfilment & Customer Experience Optimization  
**Owner:** Junior Business Analyst  
**Version:** 1.0  
**Status:** Complete  
**Date:** 2026-12-09

---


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
