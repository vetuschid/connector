# Builder — T3 Candidate Ranking (DRAFT)

Regenerates `../T3_Candidate_Ranking_DRAFT.xlsm`, a macro-enabled candidate-ranking
mock-up for a T3 *Environmental Project Manager (CEQA/NEPA, California)* role.

**Principle:** the workbook fills only plain readable facts; Excel does *all* scoring
via visible formulas that reference the **Weights (DRAFT)** control-panel tab. Score is
0–100, Years is a pure additive bonus, and the single hard gate is Work Authorization.
Credential point values start blank so Danielle sets them live and watches every score
recompute. Everything is labelled **DRAFT**.

## Rebuild

```bash
pip install openpyxl oletools
cd builder
python3 build_workbook.py        # writes T3_Candidate_Ranking_DRAFT.xlsm in cwd
```

## Files

| File | Purpose |
|------|---------|
| `build_workbook.py` | Builds the 5 tabs, formulas, tables, conditional formatting, data validation and seed data with **openpyxl**, then injects the VBA project and flips the package to macro-enabled. |
| `vbaproject.py` | Assembles a complete `vbaProject.bin` (the `dir`, `PROJECT`, `PROJECTwm`, `_VBA_PROJECT` and per-module streams) from a list of modules. |
| `vbagen.py` | Low-level primitives: [MS-OVBA] source compression and a minimal [MS-CFB] compound-file writer. Run `python3 vbagen.py` / `python3 vbaproject.py` for their self-tests. |

## Why the VBA is hand-built

`openpyxl` can only *preserve* an existing `vbaProject.bin`; it cannot compile VBA. There
is no Excel in this environment, and LibreOffice Basic does not export to Excel VBA. So the
`vbaProject.bin` is generated from scratch in pure Python and injected into the OOXML zip.

## Validation

The build is validated structurally with:

- `oletools.olevba` — extracts all 7 modules with intact source (proves the CFB + `dir`
  stream are well-formed);
- `openpyxl.load_workbook(..., keep_vba=True)` — reloads the finished `.xlsm` without error;
- `olefile` strict mode — no compound-file defects.

## Tabs

1. **Weights (DRAFT)** — editable weights (defined names `FitMax`, `CredMax`, `CAMax`,
   `YearsMax`, `DegreeMax`) + a credential sub-table (`PE_pts` … `QISP_pts`, blank for
   Danielle). A SUM cell turns red unless the weights total 100.
2. **All Candidates (DRAFT)** — master Excel Table (AutoFilter, sortable, banded). Every
   score column is a visible formula referencing the Weights names; TOTAL is gated to 0
   when Work Authorized = No. Red-amber-green scale on TOTAL; rejected rows grey out.
   Double-click a **REJECT** cell to archive that candidate.
3. **New This Week (DRAFT)** / 4. **Top This Month (DRAFT)** — legacy-safe (no dynamic
   arrays) filtered mirrors of All Candidates for the last 7 / 30 days, ranked by TOTAL.
4. **Archive (DRAFT)** — where rejected candidates land (values only).
