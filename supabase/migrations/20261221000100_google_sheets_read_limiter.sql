create table if not exists public.google_sheets_read_limiter (
  limiter_id boolean primary key default true check (limiter_id),
  available_tokens double precision not null default 12 check (
    available_tokens >= 0 and available_tokens <= 12
  ),
  last_refill_at timestamptz not null default clock_timestamp()
);

insert into public.google_sheets_read_limiter (
  limiter_id,
  available_tokens,
  last_refill_at
)
values (true, 12, clock_timestamp())
on conflict (limiter_id) do nothing;

alter table public.google_sheets_read_limiter enable row level security;
revoke all on public.google_sheets_read_limiter from public, anon, authenticated;
grant all on public.google_sheets_read_limiter to service_role;

create or replace function public.acquire_google_sheets_read_permit()
returns double precision
language plpgsql
security definer
set search_path = public, pg_temp
as $$
declare
  bucket_capacity constant double precision := 12;
  refill_per_second constant double precision := 0.75;
  stored_tokens double precision;
  stored_at timestamptz;
  current_at timestamptz;
  tokens_after_refill double precision;
  wait_seconds double precision;
begin
  insert into public.google_sheets_read_limiter (
    limiter_id,
    available_tokens,
    last_refill_at
  )
  values (true, bucket_capacity, clock_timestamp())
  on conflict (limiter_id) do nothing;

  select limiter.available_tokens, limiter.last_refill_at
    into stored_tokens, stored_at
    from public.google_sheets_read_limiter as limiter
   where limiter.limiter_id = true
   for update;

  current_at := clock_timestamp();
  tokens_after_refill := least(
    bucket_capacity,
    stored_tokens +
      greatest(extract(epoch from current_at - stored_at), 0) *
        refill_per_second
  );

  if tokens_after_refill >= 1 then
    tokens_after_refill := tokens_after_refill - 1;
    wait_seconds := 0;
  else
    wait_seconds := (1 - tokens_after_refill) / refill_per_second;
  end if;

  update public.google_sheets_read_limiter
     set available_tokens = tokens_after_refill,
         last_refill_at = current_at
   where limiter_id = true;

  return wait_seconds;
end;
$$;

revoke all on function public.acquire_google_sheets_read_permit()
  from public, anon, authenticated;
grant execute on function public.acquire_google_sheets_read_permit()
  to service_role;
