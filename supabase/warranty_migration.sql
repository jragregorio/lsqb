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
