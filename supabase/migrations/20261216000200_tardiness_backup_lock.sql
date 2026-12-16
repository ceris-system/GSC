create table if not exists public.tardiness_backup_locks (
  source_spreadsheet_id text not null,
  source_sheet_name text not null,
  lock_token uuid not null,
  locked_until timestamptz not null,
  primary key (source_spreadsheet_id, source_sheet_name)
);

alter table public.tardiness_backup_locks enable row level security;

revoke all on public.tardiness_backup_locks from public, anon, authenticated;
grant all on public.tardiness_backup_locks to service_role;

create or replace function public.try_acquire_tardiness_backup_lock(
  p_source_spreadsheet_id text,
  p_source_sheet_name text,
  p_lock_token uuid,
  p_lease_seconds integer default 900
)
returns boolean
language plpgsql
security definer
set search_path = pg_catalog, public, pg_temp
as $$
declare
  affected_rows integer;
  lease_seconds integer := least(
    greatest(coalesce(p_lease_seconds, 900), 60),
    900
  );
begin
  if nullif(btrim(p_source_spreadsheet_id), '') is null
    or nullif(btrim(p_source_sheet_name), '') is null
    or p_lock_token is null
  then
    raise exception 'A source spreadsheet, sheet, and lock token are required.';
  end if;

  insert into public.tardiness_backup_locks (
    source_spreadsheet_id,
    source_sheet_name,
    lock_token,
    locked_until
  )
  values (
    p_source_spreadsheet_id,
    p_source_sheet_name,
    p_lock_token,
    clock_timestamp() + make_interval(secs => lease_seconds)
  )
  on conflict (source_spreadsheet_id, source_sheet_name)
  do update set
    lock_token = excluded.lock_token,
    locked_until = excluded.locked_until
  where public.tardiness_backup_locks.locked_until <= clock_timestamp();

  get diagnostics affected_rows = row_count;
  return affected_rows = 1;
end;
$$;

create or replace function public.release_tardiness_backup_lock(
  p_source_spreadsheet_id text,
  p_source_sheet_name text,
  p_lock_token uuid
)
returns boolean
language plpgsql
security definer
set search_path = pg_catalog, public, pg_temp
as $$
begin
  delete from public.tardiness_backup_locks
  where source_spreadsheet_id = p_source_spreadsheet_id
    and source_sheet_name = p_source_sheet_name
    and lock_token = p_lock_token;

  return found;
end;
$$;

revoke all on function public.try_acquire_tardiness_backup_lock(
  text,
  text,
  uuid,
  integer
) from public, anon, authenticated;
revoke all on function public.release_tardiness_backup_lock(
  text,
  text,
  uuid
) from public, anon, authenticated;
grant execute on function public.try_acquire_tardiness_backup_lock(
  text,
  text,
  uuid,
  integer
) to service_role;
grant execute on function public.release_tardiness_backup_lock(
  text,
  text,
  uuid
) to service_role;
