-- Per-quote down payment policy: 50%, 60% or 70% (the balance is the remainder).
alter table public.quotes
  add column if not exists down_payment_percent smallint not null default 50
    check (down_payment_percent in (50, 60, 70));
