---
name: company-branding
description: "Configure and apply a construction company's corporate visual identity (company name in Arabic and English, custom brand hex colors, logo, typography, and confidential header or footer stamp taglines) across generated RFQ workbooks, RFI logs, Dry Cost sheets, and tender deliverables. تطبيق الهوية البصرية للشركة وتوحيد مظهر ملفات وشيتات المناقصة. تضيف اسم الشركة بالعربي والإنجليزي وتنسق الجداول بألوان العلامة التجارية مع ترويسة وتذييل سري."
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

- Setting up a contractor's company name, primary/accent hex colors and header tagline once so all tender deliverables match company identity. The currency of every amount comes from the tender, never from the brand profile.
- Re-styling generated `.xlsx` RFQ packages, Bid Comparison sheets, or Dry Cost workbooks with corporate headers.

## Steps

1. Start from the template `assets/default-brand-profile.json` and ask the Engineer for their company name (required: the script stops with exit `3` without it) and colours. Style keys left out fall back to the CharterQS house values in `brand/OUTPUTS.md` (`0E1B2C`, `8A5F12`, `B42318`, Calibri).
2. Save the confirmed JSON profile (e.g., `.tender/brand-profile.json`) and apply it to workbooks via:

   ```bash
   uv run --no-project scripts/apply_contractor_brand.py --profile ".tender/brand-profile.json" --xlsx "<target.xlsx>"
   ```

## Gotchas

- Only workbooks CharterQS generated are styled (a `Provenance` sheet or the `CharterQS generated` keyword). A client's BOQ, a priced write-back or a returned RFQ is refused (exit `2`): the client's file is never restyled.
- Preserve standard cell input/formula font colors (Blue inputs, Black formulas, Green cross-sheet links) inside data rows; apply brand colors to table headers, cover sheets, and page headers only.
