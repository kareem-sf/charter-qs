---
name: company-branding
description: "Configure and apply a construction company's corporate visual identity (company name in Arabic and English, custom brand hex colors, logo, typography, default currency, and confidential header or footer stamp taglines) across generated RFQ workbooks, RFI logs, Dry Cost sheets, and tender deliverables. تطبيق الهوية البصرية للشركة وتوحيد مظهر ملفات وشيتات المناقصة. تضيف اسم الشركة بالعربي والإنجليزي وتنسق الجداول بألوان العلامة التجارية مع ترويسة وتذييل سري."
license: PolyForm-Noncommercial-1.0.0
compatibility: Python 3.11+ with openpyxl.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Contractor Corporate Branding Engine (محرك الهوية البصرية وتنسيق ملفات الشركة)

Applies consistent corporate colors, fonts, and header/footer stamps across CharterQS deliverables based on the contractor's saved brand profile.

## When to Use

- Setting up a contractor's company name, primary/accent hex colors, default currency, and header tagline once so all tender deliverables match company identity.
- Re-styling generated `.xlsx` RFQ packages, Bid Comparison sheets, or Dry Cost workbooks with corporate headers.

## Steps

1. Inspect `assets/default-brand-profile.json` or ask the Engineer for their company name, primary color, and default currency (`SAR`, `EGP`, `AED`, `USD`).
2. Save the confirmed JSON profile (e.g., `.tender/brand-profile.json`) and apply it to workbooks via:

   ```bash
   uv run --no-project scripts/apply_contractor_brand.py --profile ".tender/brand-profile.json" --xlsx "<target.xlsx>"
   ```

## Gotchas

- Preserve standard cell input/formula font colors (Blue inputs, Black formulas, Green cross-sheet links) inside data rows; apply brand colors to table headers, cover sheets, and page headers only.
