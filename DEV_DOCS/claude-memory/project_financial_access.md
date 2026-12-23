---
name: project-financial-access
description: "Who sees money since 2026-12-23: Keith, Martin, Janelle (5% stakeholder) all; Henry operations only, none; Liz deactivated"
metadata:
  type: project
---

Keith, 2026-12-23: Liz's access removed; Janelle is a 5% stakeholder and sees everything financial; Henry has no
financials, operational team access only. Set by `profiles.financial_access` (migration 299), edited in Users -> person.

**Why:** 298 found any signed-in account could read the P&L; Keith then ruled person by person.
**How to apply:** never re-promote Henry to master_admin (supersedes [[project_site_owner_and_admin_access]]). Henry's machine
may still hold the repo and `.env` keys, which bypass this: raised with Keith 2026-12-23, his decision pending.
