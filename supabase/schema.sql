create extension if not exists pgcrypto;

create table if not exists public.clients (
  id uuid primary key default gen_random_uuid(),
  user_id uuid not null references auth.users(id) on delete cascade,
  name text,
  sns_link text,
  phone text,
  nationality text,
  visa_type text not null default 'other',
  employer_company text,
  lead_source text not null default 'facebook',
  referral_detail text,
  partner_name text,
  desired_area text,
  desired_station text,
  work_station text,
  budget text,
  desired_move_in_date date,
  preferred_contact text,
  status text not null default 'new',
  application_date date,
  approval_date date,
  contract_date date,
  actual_move_in_date date,
  commission_amount integer,
  company_revenue integer,
  commission_paid_date date,
  notes text,
  calendar_linked boolean not null default false,
  utilities jsonb not null default '{"electricity": false, "water": false, "gas": false}'::jsonb,
  created_at timestamptz not null default timezone('utc', now()),
  updated_at timestamptz not null default timezone('utc', now())
);

create index if not exists clients_user_id_idx on public.clients(user_id);
create index if not exists clients_created_at_idx on public.clients(created_at desc);

create or replace function public.set_updated_at()
returns trigger
language plpgsql
as $$
begin
  new.updated_at = timezone('utc', now());
  return new;
end;
$$;

DROP TRIGGER IF EXISTS trg_clients_set_updated_at ON public.clients;
create trigger trg_clients_set_updated_at
before update on public.clients
for each row
execute function public.set_updated_at();

alter table public.clients enable row level security;

create policy "Users can view their own clients"
on public.clients
for select
using ((select auth.uid()) = user_id);

create policy "Users can insert their own clients"
on public.clients
for insert
with check ((select auth.uid()) = user_id);

create policy "Users can update their own clients"
on public.clients
for update
using ((select auth.uid()) = user_id)
with check ((select auth.uid()) = user_id);

create policy "Users can delete their own clients"
on public.clients
for delete
using ((select auth.uid()) = user_id);
