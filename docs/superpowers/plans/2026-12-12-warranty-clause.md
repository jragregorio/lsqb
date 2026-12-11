# Warranty Clause Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Per-quote motor and mechanism warranty durations, edited in Admin Tools and printed as a summary tile and Section 5 on the contract's Terms page.

**Architecture:** Same pattern as the per-quote Down Payment Policy: fields on `state.quoteMeta`, optional `quotes` columns detected by `ensureQuoteSchemaSupport`, a control block in the Admin Tools drawer, and data passed to `buildContractPdfDefinition` through `buildContractPreviewData`.

**Tech Stack:** Vanilla JS module (`app.js`), `index.html`, `styles.css`, Supabase (Postgres), pdfMake.

**Spec:** `docs/superpowers/specs/2026-12-12-warranty-clause-design.md`

## Global Constraints

- Defaults for new quotes: Motor 3 years, Mechanism Lifetime (`mechanismYears` default 1 when Lifetime is turned off).
- Years are whole numbers from 1 to 10.
- The Terms page (header, strip, columns, signature box) must stay on one page for payment options `luxe`, `monique-elena`, `jan-monique`, `monique`, `jeremiah`.
- Section 5 copy is fixed except the durations: "Motor: N years. Mechanism: Lifetime (tracks, roller tubes, chains and brackets)." and "Conditions: Covers manufacturing defects from the installation date, once the contract is fully paid. Excludes fabric fading or shrinkage, water damage, misuse, power surges, and work by others."
- "1 year" / "N years" in Section 5; "1 yr" / "N yrs" in the tile.
- No motorized items on the quote → no Motor text in the tile or Section 5.
- The app must keep saving and loading quotes before the SQL migration is run.
- No test framework exists. Verify in the browser preview (`.claude/launch.json` config `lsqb`, http://localhost:8000) by importing a copy of `app.js` that appends `window.__t = { ...names }` and calling the named functions, as was done for the layout render.

## Review Focus

1. Years field cleared, 0, negative, 11+, or decimal → saved and printed as a valid whole number 1–10 (fallback to the default), never "NaN years". Test in Task 1.
2. Quote saved before the migration ran, then reopened → warranty shows defaults, save does not error. Test in Task 1.
3. Lifetime on → years input disabled but its value kept; turning Lifetime off restores the last years. Test in Task 2.
4. Quote with zero motorized rows → tile reads "Mechanism lifetime" only and Section 5 has no Motor text. Test in Task 3.
5. Longest strings ("Motor 10 yrs" / "Mechanism 10 yrs") keep the Terms page on one page. Test in Task 3.

---

### Task 1: Warranty data on the quote (state, normalize, Supabase)

**Files:**
- Create: `supabase/warranty_migration.sql`
- Modify: `app.js` (quoteMeta defaults next to `downPaymentPercent: 50`; constants next to `DOWN_PAYMENT_COLUMN`; `ensureQuoteSchemaSupport`; `applyOptionalQuotePayloadFields`; quote select column builder that pushes `DOWN_PAYMENT_COLUMN`; every place `mapQuoteDownPaymentFromRow` is spread, including the saved-quote mapping)

**Interfaces:**
- Produces:
  - `const WARRANTY_DEFAULTS = { motorYears: 3, mechanismYears: 1, mechanismLifetime: true }`
  - `const WARRANTY_COLUMNS = ["warranty_motor_years", "warranty_mechanism_years", "warranty_mechanism_lifetime"]`
  - `let supportsWarrantyColumns = false` (reset to false where `supportsDownPaymentColumn` is reset)
  - `normalizeWarrantyYears(value, fallback) -> number` (integer 1–10, else `fallback`)
  - quoteMeta fields `warrantyMotorYears`, `warrantyMechanismYears`, `warrantyMechanismLifetime`
  - `getQuoteWarranty() -> { motorYears: number, mechanismYears: number, mechanismLifetime: boolean }`
  - `mapQuoteWarrantyFromRow(row) -> { warrantyMotorYears, warrantyMechanismYears, warrantyMechanismLifetime }` (missing columns → defaults)

- [ ] **Step 1: Write the migration**

`supabase/warranty_migration.sql`, `alter table public.quotes add column if not exists` for:
`warranty_motor_years smallint not null default 3 check (warranty_motor_years between 1 and 10)`,
`warranty_mechanism_years smallint not null default 1 check (warranty_mechanism_years between 1 and 10)`,
`warranty_mechanism_lifetime boolean not null default true`.

- [ ] **Step 2: Implement the interfaces above**

Detection: one `select(WARRANTY_COLUMNS.join(", ")).limit(1)` in `ensureQuoteSchemaSupport`, mirroring the down payment check. Payload: add the three columns only when `supportsWarrantyColumns`. Mapping fallback when unsupported: map from current `state.quoteMeta` values (as the down payment mapping does). New Quote resets to defaults through the quoteMeta default object.

- [ ] **Step 3: Verify in the preview**

In the preview console with the exposed copy:
```js
const n = __t.normalizeWarrantyYears;
[n("", 3), n(0, 3), n(-2, 3), n(11, 3), n(2.5, 3), n("4", 3), n(10, 3)]
// expected: [3, 3, 3, 3, 3, 4, 10]
__t.mapQuoteWarrantyFromRow({})
// expected: { warrantyMotorYears: 3, warrantyMechanismYears: 1, warrantyMechanismLifetime: true }
__t.mapQuoteWarrantyFromRow({ warranty_motor_years: 5, warranty_mechanism_years: 2, warranty_mechanism_lifetime: false })
// expected: { warrantyMotorYears: 5, warrantyMechanismYears: 2, warrantyMechanismLifetime: false }
```
Then, signed in, load a saved quote and click Save Quote: no error status (migration not yet run).

- [ ] **Step 4: Commit**

```bash
git add supabase/warranty_migration.sql app.js
git commit -m "Add per-quote warranty fields and migration"
```

### Task 2: Admin Tools warranty controls

**Files:**
- Modify: `index.html` (new block directly after the Down Payment Policy block, `#down-payment-policy-hint`)
- Modify: `app.js` (`refs`, event binding next to `downPaymentPolicySelect`, render call next to `syncDownPaymentControls`)
- Modify: `styles.css` only if the row needs layout (reuse existing admin field styles)

**Interfaces:**
- Consumes: Task 1 quoteMeta fields, `normalizeWarrantyYears`, `supportsWarrantyColumns`, `quoteSchemaSupportChecked`
- Produces: element ids `warranty-motor-years`, `warranty-mechanism-years`, `warranty-mechanism-lifetime`, `warranty-hint`; `syncWarrantyControls() -> void`

- [ ] **Step 1: Add the markup**

Label "Warranty". Two number inputs (`min="1" max="10" step="1"`) labelled "Motor (years)" and "Mechanism (years)", and a checkbox "Lifetime" beside the mechanism input. Hint `#warranty-hint`.

- [ ] **Step 2: Implement `syncWarrantyControls()` and listeners**

On `change`: normalize with `normalizeWarrantyYears(value, current)`, write to `state.quoteMeta`, write the normalized value back to the input, call `persistDraftChange()`. Lifetime checkbox sets `warrantyMechanismLifetime` and disables the mechanism input (value untouched). Hint text: when `runtime.session && quoteSchemaSupportChecked && !supportsWarrantyColumns`: "Not saved with quotes yet: run the warranty SQL migration in Supabase. Until then this resets to the defaults when a quote is reopened."; otherwise "Printed in the contract's Terms (tile and Section 5). Motor is left out when the quote has no motorized items. Saved with this quote." Call it wherever `syncDownPaymentControls()` is called.

- [ ] **Step 3: Verify in the preview**

Open Admin Tools. Type `12` in Motor → field shows `3` (previous value). Tick Lifetime → mechanism input disabled; untick → previous mechanism value still there. New Quote → 3 / 1 / Lifetime ticked. Reload the page → draft values persist (localStorage).

- [ ] **Step 4: Commit**

```bash
git add index.html app.js styles.css
git commit -m "Add warranty controls to Admin Tools"
```

### Task 3: Warranty on the contract PDF Terms page

**Files:**
- Modify: `app.js` (`buildContractPreviewData`; `buildContractPdfDefinition`: `termsBodySize`, `termsText` line height, `termsGlance`, `buildGlanceCell`, right column after Section 4, `buildSignatureLine`, `termsAcceptance`)

**Interfaces:**
- Consumes: `getQuoteWarranty()` (Task 1), `isMotorizedMaterialRow(row)` (existing)
- Produces:
  - `contract.warranty = { showMotor: boolean, motorYears, mechanismYears, mechanismLifetime }`
  - `formatWarrantyYears(years, { short = false } = {}) -> string` ("1 year"/"N years"; short "1 yr"/"N yrs")
  - `buildWarrantyTileText(warranty) -> string` (e.g. `"Motor 3 yrs\nMechanism lifetime"`, or `"Mechanism lifetime"` / `"Mechanism 2 yrs"` without motor)

- [ ] **Step 1: Add the data**

`showMotor` is true when any non-note measurement row on the quote satisfies `isMotorizedMaterialRow`.

- [ ] **Step 2: Lay out the PDF**

- `termsBodySize` 8.8 → 8.4; `termsText` `lineHeight` 1.3 → 1.25 (only that helper).
- Glance strip: 5 columns (`widths` five `"*"`, `vLineWidth` outer index 5), fifth cell `buildGlanceCell("WARRANTY", buildWarrantyTileText(contract.warranty))`; tile value font 8 (was 9) for all five tiles.
- Right column after Section 4: `termsSection("5", "Warranty", [...], { topMargin: 8 })` with a `termsText` of titled runs `Motor` (only if `showMotor`) and `Mechanism`, then `termsEntry("Conditions", <spec copy>)`. Mechanism reads "Lifetime (tracks, roller tubes, chains and brackets)." or "N years (tracks, roller tubes, chains and brackets)."
- Signature: spacer margin bottom 20 → 12; intro text margin bottom 14 → 6.

- [ ] **Step 3: Verify the page count and look**

In the preview, render with the exposed copy (as in the layout spike): for each payment option `luxe`, `monique-elena`, `jan-monique`, `monique`, `jeremiah`, and for warranty `{ showMotor: true, motorYears: 10, mechanismYears: 10, mechanismLifetime: false }` and `{ showMotor: false, ... mechanismLifetime: true }`, the PDF has the quote pages plus exactly one Terms page (count `/Type /Page`; with `lineItems: []` expected total 2). Screenshot the Terms page for the default case and compare with `mockup/warranty-option-a-terms-page.jpg`. Check `buildWarrantyTileText({ showMotor: false, mechanismYears: 1, mechanismLifetime: true })` === `"Mechanism lifetime"` and `formatWarrantyYears(1)` === `"1 year"`, `formatWarrantyYears(4, { short: true })` === `"4 yrs"`.

- [ ] **Step 4: Commit**

```bash
git add app.js
git commit -m "Print warranty tile and Section 5 in contract terms"
```

### Task 4: Release

**Files:**
- Modify: `index.html` (version `5.4.35` → `5.4.36` in title, CSS/JS cache-busting query, brand version)

- [ ] **Step 1: Bump the version and export a real quote PDF in the preview (signed in) to confirm the Terms page is one page**
- [ ] **Step 2: Commit** `Release v5.4.36: per-quote warranty (motor years, mechanism years or lifetime) in Admin Tools, printed in the contract Terms.` with the spec and plan files; push only when the user asks. Remind the user to run `supabase/warranty_migration.sql` in Supabase.
