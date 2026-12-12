-- Підготовча схема Supabase. Виконувати окремим етапом після створення проєкту.
-- Ця схема ще не підключена до app.js.
create table if not exists public.products (
  id uuid primary key default gen_random_uuid(),
  name text not null,
  volume text,
  category text not null default 'Інше',
  created_at timestamptz not null default now()
);

create table if not exists public.import_batches (
  id uuid primary key default gen_random_uuid(),
  source_type text not null check (source_type in ('stocks','report','additional','sales')),
  file_name text not null,
  report_date date,
  uploaded_at timestamptz not null default now(),
  payload jsonb not null default '[]'::jsonb
);

create index if not exists import_batches_source_date_idx
  on public.import_batches(source_type, report_date desc);

-- УВАГА: політики доступу (RLS) та спосіб входу користувачів потрібно
-- узгодити до відкриття спільної бази. Не вимикайте RLS для публічного доступу.
