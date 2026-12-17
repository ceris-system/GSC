create table if not exists public.absent_monitoring_details (
  source_spreadsheet_id text not null,
  employee_code text not null,
  absence_date date not null,
  field text not null check (
    field in (
      'relievers',
      'specificreasonofabsent',
      'typeofleave',
      'withinformtocoordinator',
      'withleaveform',
      'remarks',
      'transfertoidr'
    )
  ),
  value text not null,
  updated_by uuid references public.profiles (id) on delete set null,
  updated_at timestamptz not null default now(),
  primary key (source_spreadsheet_id, employee_code, absence_date, field)
);

create index if not exists absent_monitoring_details_source_date_idx
  on public.absent_monitoring_details (
    source_spreadsheet_id,
    absence_date,
    employee_code
  );

alter table public.absent_monitoring_details enable row level security;

revoke all on public.absent_monitoring_details from public, anon, authenticated;
grant all on public.absent_monitoring_details to service_role;
