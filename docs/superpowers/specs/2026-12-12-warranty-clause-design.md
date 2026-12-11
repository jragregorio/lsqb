# Warranty clause on the contract PDF — design

Status: approved 2026-12-12 (small change)

## Intent

The Terms of Contract needs a warranty clause. The warranty periods change with
the brand used (motors run 3–5 years depending on brand; mechanisms are
lifetime), so the durations are set per quote instead of being fixed text.

## Goals

- A "Warranty" tile in the Terms summary strip and a "5 · Warranty" section in
  the right column, under Customer Cancellation of Order (layout "Option A").
- Admin Tools controls, saved with each quote (same pattern as Down Payment
  Policy):
  - Motor warranty: number of years.
  - Mechanism warranty: number of years, plus a "Lifetime" toggle. With the
    toggle on, the years field is disabled and the PDF says "Lifetime".
- New quotes start at Motor 3 years, Mechanism Lifetime.
- When a quote has no motorized items, the Motor part is left out of both the
  tile and Section 5.
- The Terms page stays on one page, signature box included.

## Non-goals

- No free-text editing of the warranty wording; only the durations change. The
  "Conditions" sentence is fixed text.
- No company-wide settings table; defaults live in code.
- No change to the acknowledgement receipt.

## Anti-goals

- The signature box falling onto its own page.

## Approaches considered

- A. Section 5 in the right column plus a summary tile (picked: the clause is
  short, and it keeps the contract to one Terms page).
- B. Full-width band before the signatures (pushes signatures to a new page).
- C. Separate warranty page (room for detail, but adds a page for a short
  clause).
- D. Summary on the quote page plus Section 5 (duplicated content).

Storage: per-quote columns on `quotes` (picked, matches down payment policy and
the user's per-quote requirement) over a company-wide settings table.

## Decided details

- PDF text (motor shown):
  - Tile: `WARRANTY` / `Motor N yrs` / `Mechanism lifetime` (or `M yrs`), value
    at 8pt so five tiles stay two lines tall.
  - Section 5: "Motor: N years. Mechanism: Lifetime (tracks, roller tubes,
    chains and brackets)." then "Conditions: Covers manufacturing defects from
    the installation date, once the contract is fully paid. Excludes fabric
    fading or shrinkage, water damage, misuse, power surges, and work by
    others."
  - Use "1 year" / "N years" for singular/plural.
- Space: terms body text 8.8pt → 8.4pt with line height 1.25 (was 1.3);
  signature box spacer 20 → 12 and its intro margin 14 → 6. Verified in a
  render to fit on one page for every payment option (luxe, monique-elena,
  jan-monique, monique, jeremiah).
- Database: `supabase/warranty_migration.sql` adds
  `warranty_motor_years smallint not null default 3`,
  `warranty_mechanism_years smallint not null default 1`,
  `warranty_mechanism_lifetime boolean not null default true` to `quotes`.
  The app detects the columns the way it detects `down_payment_percent` and
  keeps working (with defaults) before the migration is run.
- Valid range for years: 1–10, whole numbers.

## Left to the builder

- Exact Admin Tools placement (next to Down Payment Policy) and markup, using
  existing field styles.
- "Has motorized items" check reuses `isMotorizedMaterialRow` over the quote's
  measurement rows.
