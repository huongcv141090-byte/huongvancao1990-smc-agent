# Chemical In/Out Tracking Template — ZDHC · Higg FEM · GRS

A single Excel workbook for tracking chemical inventory **in and out** of a
textile / footwear / apparel facility, designed to satisfy the chemical-data
requirements of three standards at once:

- **ZDHC** — Chemical Inventory List (CIL) for the Gateway **InCheck** report, plus **MRSL v3.1** conformance tracking.
- **Higg FEM** — Chemical Management section (CIL, MRSL screening, input/output records, storage & EHS, wastewater).
- **GRS 4.0** — Restricted Substances List screening, supplier declarations, input↔output linkage to GRS production lots / Transaction Certificates (with OEKO-TEX / ECO PASSPORT / bluesign overlap).

> **File:** [`Chemical_InOut_Tracking_Template.xlsx`](./Chemical_InOut_Tracking_Template.xlsx)
> Opens in Excel 2016+ and LibreOffice Calc. No macros.

---

## Workbook structure

| Sheet | Purpose |
|-------|---------|
| **00 Facility Info** | One-time header per reporting period: facility name/IDs (ZDHC Supplier ID, Higg ID, GRS license), reporting period, signed chemical-management policy, sign-off. Includes the colour legend. |
| **01 Master Chemical List** | The canonical CIL — one row per chemical product (31 columns). Identity, hazard, SDS, MRSL conformance level + version + Gateway ID, certifier & cert dates, GRS RSL / unified screening result, on-hand balance (auto). `Material Code` is the primary key joining every other sheet. |
| **02 Inbound** | Receiving log — one row per delivery (PO, invoice, batch/lot, qty, **expiry**, cert/SDS/DoC received, storage location, inspector). |
| **03 Outbound** | Consumption log — one row per issue to production, incl. **GRS production lot + Transaction Certificate** linkage. |
| **04 Waste** | Disposal log — qty, reason, method/destination, licensed hauler, **hazardous waste manifest number**. |
| **05 Stock Balance** | Auto mass-balance per material: opening + received − consumed − wasted = computed on-hand, physical count, **variance %**, reorder flag, earliest-expiry **FEFO alert**. |
| **06 Doc Register** | Every SDS / MRSL cert / ECO PASSPORT / DoC / test report with issue & expiry dates. Status column auto-flags **EXPIRED / EXPIRING (≤90d) / VALID**. |
| **07 Screening** | Per-product RSL screening vs ZDHC MRSL, GRS Appendix A families and OEKO-TEX limits, with a single **unified most-stringent** result. |
| **08 Storage & EHS** | Storage zones, containment/bunding, segregation class, PPE, spill response, inspections, worker training. |
| **09 Wastewater** | ZDHC Wastewater Guidelines results for wet processes (Foundational / Progressive / Aspirational). |
| **10 Dashboard** | Auto-calculated audit KPIs (see below). |
| **11 Field Map** | Field-by-field **M / O / —** mapping across ZDHC, Higg FEM and GRS. |
| **REF** | Dropdown / validation lists (units, conformance levels, categories, certifiers, etc.). Do not delete. |

### Header colour legend
- **Red** — mandatory in at least one standard.
- **Blue** — optional / recommended.
- **Green** — key column or auto-calculated (don't overwrite the formula).
- **Yellow cells** — fields you fill in.

---

## How it works (automation)

- **Material Code** joins the Master List ↔ Inbound ↔ Outbound ↔ Waste ↔ Stock Balance ↔ Screening.
- **Stock Balance** pulls totals with `SUMIFS` from the three logs and computes on-hand + mass-balance variance.
- **Master List** shows live on-hand via `VLOOKUP` into Stock Balance.
- **Doc Register** and **Stock Balance** raise expiry / FEFO / reorder flags with date formulas.
- **Dashboard** rolls everything up, including **mass-weighted conformance** (`% conformant by mass`), which mirrors how ZDHC InCheck scores an inventory — the figure auditors care about most.

### Dashboard KPIs
- Conformance: % products and **% by mass** MRSL-conformant, counts/by-mass per Level 0–3, # non-registered, % on current MRSL v3.1.
- Document health: missing SDS / CAS, SDS older than 3 years, certs expired / expiring ≤90d, missing GRS DoC.
- GRS/RSL screening: # fails, # products screened.
- Inventory & mass balance: below-reorder count, FEFO alerts, variances > 5%, total received/consumed/wasted.
- EHS & wastewater: records logged, wastewater fails.

---

## Key design cautions (from the standards research)

- **Formulator ≠ supplier** — kept as separate columns. Gateway matching uses *formulator + product name + Gateway ID*, not the trader.
- **Conformance is product-level, not CAS-level** — match inventory on the registered product, not CAS alone.
- **Expiry monitoring is load-bearing** — expired certificates silently lower an InCheck score and fail Higg/GRS audits; surfaced via the Doc Register + Dashboard.
- **One unified screening field** stores the most-stringent result across GRS RSL ∪ ZDHC MRSL ∪ OEKO-TEX to avoid duplicate audit work.
- **Verify before locking in:** the exact ZDHC InCheck weighting formula and Gateway schema are not publicly published, and GRS/OEKO-TEX substance lists are version-dependent. Validate field names and RSL families against the current published guidelines (ZDHC Performance InCheck Guidelines, MRSL v3.1, GRS 4.0 Appendix A, OEKO-TEX annexes) before relying on this for formal compliance.

---

## Regenerating the workbook

The `.xlsx` is generated by a self-contained script (standard library only — no
`openpyxl`/`pandas` needed):

```bash
python tools/build_template.py Chemical_InOut_Tracking_Template.xlsx
```

Edit field lists, dropdowns, sheets or KPI formulas in
[`tools/build_template.py`](./tools/build_template.py) and re-run to rebuild.
