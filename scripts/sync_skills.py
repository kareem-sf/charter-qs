#!/usr/bin/env python3
"""Vendor canonical _shared/*.py modules and companion CLIs into each skill's scripts/ folder across all Role Packs."""

from __future__ import annotations

import argparse
import hashlib
import shutil
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
SHARED_DIR = REPO_ROOT / "_shared"

SKILL_SHARED_MAP: dict[str, list[str]] = {
    # Main Contractor (14 skills)
    "contractor/skills/tender-graph": ["qs_graph_db.py", "qs_excel_engine.py", "qs_pdf_vision.py", "qs_schedule_engine.py", "qs_qto_engine.py", "qs_eitl.py"],
    "contractor/skills/tender-brief": ["qs_graph_db.py", "qs_excel_engine.py", "qs_pdf_vision.py", "qs_schedule_engine.py", "qs_qto_engine.py", "qs_eitl.py"],
    "contractor/skills/tender-rfi-hunter": ["qs_graph_db.py", "qs_excel_engine.py", "qs_pdf_vision.py", "qs_schedule_engine.py", "qs_qto_engine.py", "qs_eitl.py"],
    "contractor/skills/qto-takeoff-verifier": ["qs_graph_db.py", "qs_excel_engine.py", "qs_qto_engine.py", "qs_eitl.py"],
    "contractor/skills/boq-packager": ["qs_graph_db.py", "qs_excel_engine.py", "qs_eitl.py"],
    "contractor/skills/bid-leveler": ["qs_graph_db.py", "qs_excel_engine.py", "qs_pdf_vision.py", "qs_eitl.py"],
    "contractor/skills/dry-cost-builder": ["qs_graph_db.py", "qs_excel_engine.py", "qs_eitl.py"],
    "contractor/skills/commercial-closer": ["qs_graph_db.py", "qs_excel_engine.py", "qs_eitl.py"],
    "contractor/skills/xlsx": ["qs_excel_engine.py", "qs_eitl.py"],
    "contractor/skills/pdf": ["qs_excel_engine.py", "qs_pdf_vision.py", "qs_eitl.py"],
    "contractor/skills/docx": ["qs_eitl.py"],
    "contractor/skills/pptx": ["qs_eitl.py"],
    "contractor/skills/company-branding": ["qs_eitl.py"],
    # Consultant / PQS (4 skills)
    "consultant/skills/cost-plan-nrm": ["qs_excel_engine.py", "qs_eitl.py"],
    "consultant/skills/pte-and-boq-auditor": ["qs_excel_engine.py", "qs_eitl.py"],
    "consultant/skills/tender-evaluation-report": ["qs_excel_engine.py", "qs_eitl.py"],
    "consultant/skills/interim-valuation-certifier": ["qs_excel_engine.py", "qs_eitl.py"],
    "consultant/skills/variation-and-final-account": ["qs_excel_engine.py", "qs_eitl.py"],
    # Subcontractor
    "subcontractor/skills/scope-and-attendance-auditor": ["qs_excel_engine.py", "qs_eitl.py"],
    "subcontractor/skills/trade-quotation-builder": ["qs_excel_engine.py", "qs_eitl.py"],
    "subcontractor/skills/subcontract-payment-application": ["qs_excel_engine.py", "qs_eitl.py"],
    "subcontractor/skills/subcontract-terms-risk-review": ["qs_excel_engine.py", "qs_eitl.py"],
    # Claims & Disputes
    "claims/skills/delay-analysis-tia": ["qs_excel_engine.py", "qs_eitl.py", "qs_schedule_engine.py", "qs_graph_db.py"],
    "claims/skills/delay-quantum": ["qs_excel_engine.py", "qs_eitl.py"],
    "claims/skills/notice-time-bar-tracker": ["qs_excel_engine.py", "qs_eitl.py"],
    # Client / Employer
    "client/skills/capex-feasibility-cashflow": ["qs_excel_engine.py", "qs_eitl.py"],
    "client/skills/award-governance-gate": ["qs_excel_engine.py", "qs_eitl.py"],
    "client/skills/change-control-board": ["qs_excel_engine.py", "qs_eitl.py"],
    "client/skills/drawdown-and-retention-ledger": ["qs_excel_engine.py", "qs_eitl.py"],
    # Supplier / Manufacturer
    "supplier/skills/supplier-quote-builder": ["qs_excel_engine.py", "qs_eitl.py"],
    "supplier/skills/price-escalation-calculator": ["qs_excel_engine.py", "qs_eitl.py"],
    "supplier/skills/delivery-schedule-from-programme": ["qs_excel_engine.py", "qs_eitl.py", "qs_schedule_engine.py", "qs_graph_db.py"],
    # Lender's Technical Advisor / Project Monitor
    "lender/skills/drawdown-verification": ["qs_excel_engine.py", "qs_eitl.py"],
    "lender/skills/cost-to-complete-and-contingency-adequacy": ["qs_excel_engine.py", "qs_eitl.py"],
    "lender/skills/programme-slippage-monitor": ["qs_excel_engine.py", "qs_eitl.py", "qs_schedule_engine.py", "qs_graph_db.py"],
}

COMPANION_CLI_VENDORS = [
    ("contractor/skills/xlsx/scripts/recalc_and_validate_xlsx.py", "contractor/skills/bid-leveler/scripts/recalc_and_validate_xlsx.py"),
    ("contractor/skills/pdf/scripts/pdf_triage_and_crop.py", "contractor/skills/bid-leveler/scripts/pdf_triage_and_crop.py"),
    ("contractor/skills/boq-packager/scripts/parse_boq_hierarchy.py", "contractor/skills/dry-cost-builder/scripts/parse_boq_hierarchy.py"),
    ("contractor/skills/tender-graph/scripts/probe_tender_structure.py", "contractor/skills/tender-brief/scripts/probe_tender_structure.py"),
    ("contractor/skills/tender-graph/scripts/probe_tender_structure.py", "contractor/skills/tender-rfi-hunter/scripts/probe_tender_structure.py"),
    ("contractor/skills/tender-graph/scripts/ingest_tender.py", "contractor/skills/tender-brief/scripts/ingest_tender.py"),
    ("contractor/skills/tender-graph/scripts/ingest_tender.py", "contractor/skills/tender-rfi-hunter/scripts/ingest_tender.py"),
    ("consultant/skills/interim-valuation-certifier/scripts/qs_contract_ledger.py", "consultant/skills/variation-and-final-account/scripts/qs_contract_ledger.py"),
    ("consultant/skills/interim-valuation-certifier/scripts/qs_contract_ledger.py", "client/skills/change-control-board/scripts/qs_contract_ledger.py"),
    ("consultant/skills/interim-valuation-certifier/scripts/qs_contract_ledger.py", "client/skills/drawdown-and-retention-ledger/scripts/qs_contract_ledger.py"),
    ("consultant/skills/interim-valuation-certifier/scripts/qs_contract_ledger.py", "consultant/skills/cost-plan-nrm/scripts/qs_contract_ledger.py"),
    ("consultant/skills/interim-valuation-certifier/scripts/qs_contract_ledger.py", "consultant/skills/pte-and-boq-auditor/scripts/qs_contract_ledger.py"),
    ("consultant/skills/interim-valuation-certifier/scripts/qs_contract_ledger.py", "consultant/skills/tender-evaluation-report/scripts/qs_contract_ledger.py"),
    ("consultant/skills/interim-valuation-certifier/scripts/qs_contract_ledger.py", "client/skills/capex-feasibility-cashflow/scripts/qs_contract_ledger.py"),
    ("consultant/skills/interim-valuation-certifier/scripts/qs_contract_ledger.py", "client/skills/award-governance-gate/scripts/qs_contract_ledger.py"),
    # Rule-type Facts (no rule inferred from printed figures), document conflicts and rounding stages
    ("consultant/skills/interim-valuation-certifier/scripts/qs_rule_facts.py", "consultant/skills/variation-and-final-account/scripts/qs_rule_facts.py"),
    ("consultant/skills/interim-valuation-certifier/scripts/qs_rule_facts.py", "consultant/skills/cost-plan-nrm/scripts/qs_rule_facts.py"),
    ("consultant/skills/interim-valuation-certifier/scripts/qs_rule_facts.py", "consultant/skills/pte-and-boq-auditor/scripts/qs_rule_facts.py"),
    ("consultant/skills/interim-valuation-certifier/scripts/qs_rule_facts.py", "consultant/skills/tender-evaluation-report/scripts/qs_rule_facts.py"),
    ("consultant/skills/interim-valuation-certifier/scripts/qs_rule_facts.py", "client/skills/change-control-board/scripts/qs_rule_facts.py"),
    ("consultant/skills/interim-valuation-certifier/scripts/qs_rule_facts.py", "client/skills/drawdown-and-retention-ledger/scripts/qs_rule_facts.py"),
    ("consultant/skills/interim-valuation-certifier/scripts/qs_rule_facts.py", "client/skills/capex-feasibility-cashflow/scripts/qs_rule_facts.py"),
    ("consultant/skills/interim-valuation-certifier/scripts/qs_rule_facts.py", "client/skills/award-governance-gate/scripts/qs_rule_facts.py"),
    ("consultant/skills/interim-valuation-certifier/scripts/qs_rule_facts.py", "subcontractor/skills/scope-and-attendance-auditor/scripts/qs_rule_facts.py"),
    ("consultant/skills/interim-valuation-certifier/scripts/qs_rule_facts.py", "subcontractor/skills/trade-quotation-builder/scripts/qs_rule_facts.py"),
    ("consultant/skills/interim-valuation-certifier/scripts/qs_rule_facts.py", "subcontractor/skills/subcontract-payment-application/scripts/qs_rule_facts.py"),
    ("consultant/skills/interim-valuation-certifier/scripts/qs_rule_facts.py", "subcontractor/skills/subcontract-terms-risk-review/scripts/qs_rule_facts.py"),
    # Words-versus-figures reader (canonical copy in tender-evaluation-report)
    ("consultant/skills/tender-evaluation-report/scripts/qs_number_words.py", "subcontractor/skills/subcontract-terms-risk-review/scripts/qs_number_words.py"),
    # Subcontractor: schema-bound RFQ reader and LibreOffice value reconciler (canonical copy lives in the owning skill)
    ("subcontractor/skills/trade-quotation-builder/scripts/qs_rfq_contract.py", "subcontractor/skills/scope-and-attendance-auditor/scripts/qs_rfq_contract.py"),
    ("subcontractor/skills/subcontract-payment-application/scripts/qs_commercial_xlsx.py", "subcontractor/skills/trade-quotation-builder/scripts/qs_commercial_xlsx.py"),
    ("subcontractor/skills/subcontract-payment-application/scripts/qs_commercial_xlsx.py", "claims/skills/delay-analysis-tia/scripts/qs_commercial_xlsx.py"),
    ("subcontractor/skills/subcontract-payment-application/scripts/qs_commercial_xlsx.py", "claims/skills/delay-quantum/scripts/qs_commercial_xlsx.py"),
    ("subcontractor/skills/subcontract-payment-application/scripts/qs_commercial_xlsx.py", "claims/skills/notice-time-bar-tracker/scripts/qs_commercial_xlsx.py"),
    ("subcontractor/skills/subcontract-payment-application/scripts/qs_commercial_xlsx.py", "supplier/skills/supplier-quote-builder/scripts/qs_commercial_xlsx.py"),
    ("subcontractor/skills/subcontract-payment-application/scripts/qs_commercial_xlsx.py", "supplier/skills/price-escalation-calculator/scripts/qs_commercial_xlsx.py"),
    ("subcontractor/skills/subcontract-payment-application/scripts/qs_commercial_xlsx.py", "supplier/skills/delivery-schedule-from-programme/scripts/qs_commercial_xlsx.py"),
    ("subcontractor/skills/subcontract-payment-application/scripts/qs_commercial_xlsx.py", "lender/skills/drawdown-verification/scripts/qs_commercial_xlsx.py"),
    ("subcontractor/skills/subcontract-payment-application/scripts/qs_commercial_xlsx.py", "lender/skills/cost-to-complete-and-contingency-adequacy/scripts/qs_commercial_xlsx.py"),
    ("subcontractor/skills/subcontract-payment-application/scripts/qs_commercial_xlsx.py", "lender/skills/programme-slippage-monitor/scripts/qs_commercial_xlsx.py"),
    # Supplier and Lender packs: cited-fact / DOCUMENT_CONFLICT / printed-figure helpers (canonical copy in supplier-quote-builder)
    ("supplier/skills/supplier-quote-builder/scripts/qs_party_facts.py", "supplier/skills/price-escalation-calculator/scripts/qs_party_facts.py"),
    ("supplier/skills/supplier-quote-builder/scripts/qs_party_facts.py", "supplier/skills/delivery-schedule-from-programme/scripts/qs_party_facts.py"),
    ("supplier/skills/supplier-quote-builder/scripts/qs_party_facts.py", "lender/skills/drawdown-verification/scripts/qs_party_facts.py"),
    ("supplier/skills/supplier-quote-builder/scripts/qs_party_facts.py", "lender/skills/cost-to-complete-and-contingency-adequacy/scripts/qs_party_facts.py"),
    ("supplier/skills/supplier-quote-builder/scripts/qs_party_facts.py", "lender/skills/programme-slippage-monitor/scripts/qs_party_facts.py"),
]


def sha256_bytes(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def sync(verify_only: bool = False) -> int:
    drift: list[str] = []
    copied = 0
    for skill_rel, modules in SKILL_SHARED_MAP.items():
        target_scripts = REPO_ROOT / skill_rel / "scripts"
        target_scripts.mkdir(parents=True, exist_ok=True)
        for mod in modules:
            src = SHARED_DIR / mod
            dst = target_scripts / mod
            if verify_only:
                if not dst.exists() or sha256_bytes(src) != sha256_bytes(dst):
                    drift.append(f"{skill_rel}/scripts/{mod}")
            else:
                shutil.copy2(src, dst)
                copied += 1

    for src_rel, dst_rel in COMPANION_CLI_VENDORS:
        src = REPO_ROOT / src_rel
        dst = REPO_ROOT / dst_rel
        if verify_only:
            if not dst.exists() or sha256_bytes(src) != sha256_bytes(dst):
                drift.append(dst_rel)
        else:
            shutil.copy2(src, dst)
            copied += 1

    if verify_only:
        if drift:
            print(f"[FAIL] Vendored modules out of sync: {drift}", file=sys.stderr)
            return 1
        print("[OK] All vendored skill modules and companion CLIs match canonical sources byte-for-byte.")
        return 0

    print(f"[OK] Vendored {copied} self-contained script copies across all role packs.")
    return 0


def main() -> None:
    parser = argparse.ArgumentParser(description="Sync or verify vendored modules across all skills.")
    parser.add_argument("--verify", action="store_true")
    args = parser.parse_args()
    sys.exit(sync(verify_only=args.verify))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
