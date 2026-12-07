---
name: project-tax-review-2026
description: "Keith's 2026 personal/business tax review lives in the planner (private, local); ownership rulings - gear = Keith/Consulting, DI = ELA's fundraiser"
metadata:
  node_type: memory
  type: project
  originSessionId: 00ca923e-1c14-4f5b-948f-116600731405
  modified: 2026-12-07T18:19:27.426Z
---

Built 2026-12-07. Keith's 2026 tax review is a local page + workbook in the planner checkout:
`Master/planner/data/tax_2026/` (builders, `decisions.json` keyed by planner uf id, `refresh_site.sh`,
README) -> `data/2026_Tax_Review.html` and `data/2026_Tax_Bucketing.xlsx`.

**Why:** it holds personal tax data (wages, unemployment, charity), so it is never committed to the
Comewith repo (master auto-deploys; this memory folder is snapshotted into git), never published.

**How to apply:** after a finance import or a site books change, run `refresh_site.sh` then both
builders. Keith's rulings that shape it: gear is Keith's, on the `consulting` ledger and rented to the
LLC; phone splits in thirds (Come With / Consulting / personal); Dance Infusion is the Emerging Leaders
Alliance's fundraiser, so it is off every Schedule C and his own money into it is a possible gift
pending ELA's 501(c)(3) status; JSD Drip is Consulting's investment, not a cost. Simplifi exports omit
Excluded rows - ask for them. See LEARNINGS §135-139, [[project-block-planner]].
