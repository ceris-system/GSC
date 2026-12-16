create table if not exists public.tardiness_archives (
  id uuid primary key default gen_random_uuid(),
  source_spreadsheet_id text not null,
  source_sheet_name text not null,
  archive_spreadsheet_id text not null unique,
  archive_sheet_name text not null,
  archive_name text not null,
  archive_url text not null,
  record_count integer not null check (record_count >= 0),
  created_by uuid references public.profiles (id) on delete set null,
  archived_at timestamptz not null default now()
);

create index if not exists tardiness_archives_source_idx
  on public.tardiness_archives (
    source_spreadsheet_id,
    source_sheet_name,
    archived_at desc
  );

alter table public.tardiness_archives enable row level security;

revoke all on public.tardiness_archives from public, anon, authenticated;
grant all on public.tardiness_archives to service_role;
