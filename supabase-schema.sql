-- Б66 schema v2. Run in Supabase SQL Editor.
-- RLS is enabled. No public/anon write policies are created.
create extension if not exists pgcrypto;

create table if not exists public.products (
  id uuid primary key default gen_random_uuid(),
  name text not null,
  volume text,
  category text not null default 'Інше',
  is_active boolean not null default true,
  photos jsonb not null default '[]'::jsonb,
  main_photo_index integer not null default 0,
  aliases text[] not null default '{}',
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create table if not exists public.import_batches (
  id uuid primary key default gen_random_uuid(),
  source_type text not null check (source_type in ('stocks','report','additional','transfer')),
  file_name text not null,
  report_date date not null,
  uploaded_at timestamptz not null default now(),
  payload jsonb not null default '{}'::jsonb,
  original_file_path text
);

create table if not exists public.inventory_items (
  id uuid primary key default gen_random_uuid(),
  batch_id uuid not null references public.import_batches(id) on delete cascade,
  product_id uuid references public.products(id) on delete set null,
  product_name text not null,
  volume text,
  quantity numeric not null default 0,
  created_at timestamptz not null default now()
);

create table if not exists public.sales_rows (
  id uuid primary key default gen_random_uuid(),
  batch_id uuid not null references public.import_batches(id) on delete cascade,
  report_date date not null,
  asm text,
  route text,
  expedition_number text,
  driver_number text,
  tt_code text,
  tt_name text,
  address text,
  packages numeric not null default 0,
  sales_amount numeric not null default 0,
  raw_row jsonb not null default '{}'::jsonb
);

create index if not exists import_batches_source_date_idx on public.import_batches(source_type, report_date desc);
create index if not exists sales_rows_date_route_idx on public.sales_rows(report_date, route);
create index if not exists inventory_items_batch_idx on public.inventory_items(batch_id);

alter table public.products enable row level security;
alter table public.import_batches enable row level security;
alter table public.inventory_items enable row level security;
alter table public.sales_rows enable row level security;

-- Policies intentionally omitted until team authentication and membership rules are configured.
-- Do not add unrestricted USING (true) / WITH CHECK (true) policies for anon users.
