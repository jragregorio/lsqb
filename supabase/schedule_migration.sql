-- Per-quote schedule printed in the contract Terms (LEAD TIME / ON-SITE WORK tiles and Section 2).
-- Working days, 1-180. Each is one number or a range: *_days is the low end and *_days_to the
-- high end (null for a single number). Defaults match the original wording: 12-14 and 1-7.
-- Safe to re-run.
alter table public.quotes
  add column if not exists lead_time_days smallint not null default 12
    check (lead_time_days between 1 and 180);

alter table public.quotes
  add column if not exists lead_time_days_to smallint default 14
    check (lead_time_days_to is null or lead_time_days_to between 1 and 180);

alter table public.quotes
  add column if not exists onsite_days smallint not null default 1
    check (onsite_days between 1 and 180);

alter table public.quotes
  add column if not exists onsite_days_to smallint default 7
    check (onsite_days_to is null or onsite_days_to between 1 and 180);
