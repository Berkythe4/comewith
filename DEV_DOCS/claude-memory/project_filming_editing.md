---
name: filming-editing-316
description: Filming and editing bookings (migration 316) are built and tested but parked on branch filming-editing-316 until a new SBP_PAT exists
metadata:
  type: project
---

Filming and editing packages, the 80/20 split, service bookings and the camera hold were finished 2026-12-29 on branch `filming-editing-316`. Nothing is on prod.

**Why:** the `SBP_PAT` in `.env` was rejected (401), so migration 316 and the `rental` function could not go out. Keith approved the service terms by saying "deploy" after reading them.

**How to apply:** when Keith has a new token, follow the numbered steps at the top of CARRYOVER.md. Never merge the branch before 316 is applied.
