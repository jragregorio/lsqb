-- Per-quote schedule printed in the contract Terms (LEAD TIME / ON-SITE WORK tiles and Section 2).
-- Working days, 1-180. Each is one number or a range: *_days is the low end and *_days_to the
-- high end (null for a single number). Defaults: lead time 12-15, on-site 1-7.
-- Safe to re-run.
alter table public.quotes
  add column if not exists lead_time_days smallint not null default 12
    check (lead_time_days between 1 and 180);

alter table public.quotes
  add column if not exists lead_time_days_to smallint default 15
    check (lead_time_days_to is null or lead_time_days_to between 1 and 180);

alter table public.quotes
  add column if not exists onsite_days smallint not null default 1
    check (onsite_days between 1 and 180);

alter table public.quotes
  add column if not exists onsite_days_to smallint default 7
    check (onsite_days_to is null or onsite_days_to between 1 and 180);

-- Lead time default changed from 12-14 to 12-15. Updates the default for new
-- quotes when the column already exists; existing quotes keep their saved values.
alter table public.quotes alter column lead_time_days_to set default 15;
