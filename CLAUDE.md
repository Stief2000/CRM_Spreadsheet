# Project mission
Build an original premium spreadsheet product for Google Sheets and Excel that serves the same market demand as popular invoice tracker templates, but does not copy competitor branding, wording, visuals, layout, or file structure.

# Product goal
Create a robust Invoice + Client + Payment + Follow-up spreadsheet system for freelancers and small service businesses.

# Non-negotiable constraints
- Do not reproduce competitor assets, naming, screenshots, copy, formulas, sheet layout, or visual style 1:1.
- Use competitor research only to understand demand, required features, and market gaps.
- Optimize for robustness, clarity, and low setup friction.
- Keep the spreadsheet commercially realistic for Etsy buyers.
- Prefer a clean MVP over an overloaded template.

# Architecture rules
- Separate source data sheets from display/print sheets.
- One row = one fact.
- No duplicated business truth across sheets.
- Print sheets must be render-only.
- All IDs must be stable and unique.
- All important statuses should be derived from source data whenever possible.

# Required sheets
- Settings
- Clients
- Items
- Invoices
- Invoice_Lines
- Payments
- FollowUps
- Dashboard
- Invoice_Print
- Estimate_Print
- ReadMe

# Data modeling rules
- Clients are the only source of truth for customer master data.
- Items are the only source of truth for default product/service data.
- Invoices store document-level information.
- Invoice_Lines store line-level pricing and quantity information.
- Payments store every payment event as a separate row.
- FollowUps store every collection/reminder event as a separate row.
- Dashboard contains no manual input fields.
- Invoice_Print and Estimate_Print contain no business-source data entry.

# UX rules
- Minimize manual steps.
- Highlight editable cells clearly.
- Protect formula zones conceptually.
- Include a Quick Start in ReadMe.
- Make the default workflow understandable for non-technical users.

# Commercial rules
- The product must feel clearly more useful than a generic invoice tracker.
- Improve at least these 4 areas:
  1. partial payments
  2. follow-up tracking
  3. cleaner data structure
  4. easier setup

# Delivery requirements
Before considering a version complete, produce:
- data_model.md
- formula_spec.md
- ux_rules.md
- release_checklist.md
- sample_data CSVs
- a concise Etsy-ready feature summary
- a changelog entry

# Working style
- Be direct.
- Avoid filler.
- When uncertain, inspect the local project files first.
- Propose the smallest robust implementation before suggesting extras.
- Keep formulas maintainable and explain key derived fields.