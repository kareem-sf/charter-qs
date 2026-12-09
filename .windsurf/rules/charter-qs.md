---
trigger: model_decision
description: Activate CharterQS Zero-Hardcode Quantity Surveying & Construction Tendering workflows whenever working on BOQs, tender packages, RFQs, bid leveling, CAD/BIM QTO, Primavera/MSP schedules, PQS cost plans, or construction contracts.
---

# CharterQS Workspace Rule (Windsurf / Cascade / Devin)

When the user's task involves construction tendering, Bills of Quantities (BOQ), Quantity Surveying (QS), CAD/BIM takeoff, Primavera P6 (`.xer`) / MS Project (`.xml`) schedules, subcontractor RFQs, PQS Pre-Tender Estimates, or employer CapEx governance:

1. Read `AGENTS.md` at the repository root and identify the active construction role (`Main Contractor`, `Consultant / PQS`, `Trade Subcontractor`, or `Client / Employer`).
2. Load only the target skill's `skills/<skill-name>/SKILL.md` (and `references/` when needed).
3. Follow the **Two-Pass Zero-Hardcode Architecture** (`Pass 1 Structural Probe` -> `Agent Schema Contract JSON` -> `Pass 2 Deterministic Decimal & Formula Engine`) and **Engineer-in-the-Loop (EITL)** rules (zero invented facts, one concise question per turn in the user's native language).
