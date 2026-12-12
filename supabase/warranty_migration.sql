-- Per-quote warranty printed in the contract Terms (summary tile and Section 5).
-- Motor and mechanism durations in whole years (1-10); the mechanism can be lifetime.
alter table public.quotes
  add column if not exists warranty_motor_years smallint not null default 3
    check (warranty_motor_years between 1 and 10);

alter table public.quotes
  add column if not exists warranty_mechanism_years smallint not null default 1
    check (warranty_mechanism_years between 1 and 10);

alter table public.quotes
  add column if not exists warranty_mechanism_lifetime boolean not null default true;

-- Motor warranty range ("3-5 years"): upper end of the range, null for a single number.
-- Safe to re-run this whole file if the columns above already exist.
alter table public.quotes
  add column if not exists warranty_motor_years_to smallint
    check (warranty_motor_years_to is null or warranty_motor_years_to between 1 and 10);
