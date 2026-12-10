create table if not exists public.personnel_staffing (
  id text primary key check (id = 'network'),
  configuration jsonb not null,
  updated_at timestamptz not null default now()
);
alter table public.personnel_staffing enable row level security;
revoke all on public.personnel_staffing from anon, authenticated;
grant select, insert, update on public.personnel_staffing to service_role;
