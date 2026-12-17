create table if not exists public.dashboard_edit_queue (
  id uuid primary key default gen_random_uuid(),
  user_id uuid not null references auth.users (id) on delete cascade,
  action text not null,
  category text not null,
  spreadsheet_id text not null,
  payload jsonb not null,
  status text not null default 'queued' check (
    status in ('queued', 'processing', 'done', 'failed')
  ),
  attempts integer not null default 0 check (attempts >= 0),
  next_attempt_at timestamptz not null default now(),
  locked_until timestamptz,
  result jsonb,
  last_error text,
  notified_at timestamptz,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create index if not exists dashboard_edit_queue_pending_idx
  on public.dashboard_edit_queue (next_attempt_at, created_at)
  where status in ('queued', 'processing');

create index if not exists dashboard_edit_queue_user_recent_idx
  on public.dashboard_edit_queue (user_id, created_at desc);

create table if not exists public.dashboard_edit_queue_worker_lock (
  lock_id boolean primary key default true check (lock_id),
  lock_token uuid,
  locked_until timestamptz,
  next_allowed_at timestamptz
);

insert into public.dashboard_edit_queue_worker_lock (lock_id)
values (true)
on conflict (lock_id) do nothing;

alter table public.dashboard_edit_queue enable row level security;
alter table public.dashboard_edit_queue_worker_lock enable row level security;
revoke all on public.dashboard_edit_queue from public, anon, authenticated;
revoke all on public.dashboard_edit_queue_worker_lock from public, anon, authenticated;
grant all on public.dashboard_edit_queue to service_role;
grant all on public.dashboard_edit_queue_worker_lock to service_role;

create or replace function public.claim_dashboard_edit_queue_item(worker_token uuid)
returns setof public.dashboard_edit_queue
language plpgsql
security definer
set search_path = public, pg_temp
as $$
declare
  claimed public.dashboard_edit_queue;
begin
  update public.dashboard_edit_queue_worker_lock
     set lock_token = worker_token,
         locked_until = now() + interval '3 minutes'
   where lock_id = true
     and (
       lock_token is null
       or locked_until <= now()
       or lock_token = worker_token
     )
     and (next_allowed_at is null or next_allowed_at <= now());

  if not found then
    return;
  end if;

  select *
    into claimed
    from public.dashboard_edit_queue
   where (
     status = 'queued'
     and next_attempt_at <= now()
   ) or (
     status = 'processing'
     and locked_until <= now()
   )
   order by created_at, id
   limit 1
   for update skip locked;

  if not found then
    update public.dashboard_edit_queue_worker_lock
       set lock_token = null,
           locked_until = null
     where lock_id = true
       and lock_token = worker_token;
    return;
  end if;

  update public.dashboard_edit_queue
     set status = 'processing',
         attempts = attempts + 1,
         locked_until = now() + interval '3 minutes',
         updated_at = now()
   where id = claimed.id
   returning * into claimed;

  update public.dashboard_edit_queue_worker_lock
     set next_allowed_at = now() + interval '2200 milliseconds'
   where lock_id = true
     and lock_token = worker_token;

  return next claimed;
end;
$$;

create or replace function public.release_dashboard_edit_queue_worker_lock(worker_token uuid)
returns void
language sql
security definer
set search_path = public, pg_temp
as $$
  update public.dashboard_edit_queue_worker_lock
     set lock_token = null,
         locked_until = null
   where lock_id = true
     and lock_token = worker_token;
$$;

revoke all on function public.claim_dashboard_edit_queue_item(uuid) from public, anon, authenticated;
revoke all on function public.release_dashboard_edit_queue_worker_lock(uuid) from public, anon, authenticated;
grant execute on function public.claim_dashboard_edit_queue_item(uuid) to service_role;
grant execute on function public.release_dashboard_edit_queue_worker_lock(uuid) to service_role;
