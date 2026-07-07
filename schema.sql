-- AML Client Register — database schema for Supabase
-- Run this once in Supabase's SQL Editor (Project > SQL Editor > New query)

create extension if not exists "pgcrypto";

create table clients (
  id uuid primary key default gen_random_uuid(),
  code text default '',
  name text not null,
  entity_type text default '',
  id_type text default 'Passport',
  id_number text default '',
  id_expiry date,
  last_risk_assessment date,
  risk_rating text default '',
  notes text default '',
  created_at timestamptz default now()
);

create table documents (
  id uuid primary key default gen_random_uuid(),
  client_id uuid not null references clients(id) on delete cascade,
  name text not null,
  mime_type text default '',
  storage_path text not null,
  size bigint default 0,
  uploaded_at timestamptz default now()
);

create table settings (
  id int primary key default 1,
  id_reminder_days int default 90,
  risk_reminder_days int default 60,
  constraint settings_is_singleton check (id = 1)
);
insert into settings (id, id_reminder_days, risk_reminder_days) values (1, 90, 60);

-- Row Level Security: enabled, but open to anyone holding your project's public
-- "anon" key — same trust model as the shared Claude artifact link you had before
-- (anyone with access can read/write). See the README for how to lock this down
-- with real logins later, if you decide you want that.
alter table clients enable row level security;
alter table documents enable row level security;
alter table settings enable row level security;

create policy "anon full access" on clients for all using (true) with check (true);
create policy "anon full access" on documents for all using (true) with check (true);
create policy "anon full access" on settings for all using (true) with check (true);

-- Helpful index for the common lookup pattern (documents by client)
create index documents_client_id_idx on documents(client_id);
