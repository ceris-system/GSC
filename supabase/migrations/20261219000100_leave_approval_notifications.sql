create table if not exists public.leave_approval_notifications (
  id uuid primary key default gen_random_uuid(),
  admin_user_id uuid not null references public.profiles (id) on delete cascade,
  requester_user_id uuid references auth.users (id) on delete set null,
  source_spreadsheet_id text not null,
  source_sheet_name text not null,
  sheet_row_number integer not null check (sheet_row_number > 0),
  employee_code text not null,
  employee_name text not null,
  leave_type text not null,
  leave_start date not null,
  created_at timestamptz not null default now(),
  constraint leave_approval_notifications_request_unique
    unique (admin_user_id, source_spreadsheet_id, source_sheet_name, sheet_row_number)
);

create index if not exists leave_approval_notifications_pending_idx
  on public.leave_approval_notifications (admin_user_id, created_at desc);

alter table public.leave_approval_notifications enable row level security;
revoke all on public.leave_approval_notifications from public, anon, authenticated;
grant all on public.leave_approval_notifications to service_role;
