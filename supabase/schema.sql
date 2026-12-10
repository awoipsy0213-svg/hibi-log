-- Hibi-log v1.18.0: initialize a new company-approved Supabase project.
-- Existing projects require review of prior tables, policies and functions.
begin;
create table if not exists public.work_records (
 user_id uuid not null references auth.users(id) on delete cascade,
 id text not null check (id ~ '^[a-zA-Z0-9:-]{1,150}$'),
 kind text not null check (kind in ('attendance','travel','expense')),
 record_date date not null,
 payload jsonb not null check (jsonb_typeof(payload)='object'),
 updated_at timestamptz not null,
 deleted boolean not null default false,
 primary key(user_id,id),
 check (kind <> 'attendance' or id = 'a:' || to_char(record_date,'YYYY-MM-DD'))
);
create table if not exists public.app_preferences (
 user_id uuid not null references auth.users(id) on delete cascade,
 app_id text not null check (app_id ~ '^[a-z0-9-]{1,64}$'),
 setting_key text not null check (setting_key ~ '^[a-z0-9_]{1,64}$'),
 payload jsonb not null check (jsonb_typeof(payload)='object'),
 updated_at timestamptz not null,
 primary key(user_id,app_id,setting_key)
);
alter table public.work_records enable row level security;
alter table public.app_preferences enable row level security;
drop policy if exists hibi_records_owner on public.work_records;
drop policy if exists hibi_records_guard on public.work_records;
create policy hibi_records_owner on public.work_records for all to authenticated using ((select auth.uid())=user_id) with check ((select auth.uid())=user_id);
create policy hibi_records_guard on public.work_records as restrictive for all to authenticated using ((select auth.uid())=user_id) with check ((select auth.uid())=user_id);
drop policy if exists hibi_prefs_owner on public.app_preferences;
drop policy if exists hibi_prefs_guard on public.app_preferences;
create policy hibi_prefs_owner on public.app_preferences for all to authenticated using ((select auth.uid())=user_id) with check ((select auth.uid())=user_id);
create policy hibi_prefs_guard on public.app_preferences as restrictive for all to authenticated using ((select auth.uid())=user_id) with check ((select auth.uid())=user_id);
revoke all on public.work_records,public.app_preferences from public,anon,authenticated;
grant select,insert,update on public.work_records,public.app_preferences to authenticated;
-- No delete grant; retain tombstones. No secret/service_role key in the browser.
create or replace function public.merge_work_records(p_records jsonb)
returns void language plpgsql security invoker set search_path='' as $$
declare caller uuid := auth.uid();
begin
 if caller is null then raise exception 'Authentication required' using errcode='42501'; end if;
 if p_records is null or pg_catalog.jsonb_typeof(p_records)<>'array' then raise exception 'Invalid records'; end if;
 if pg_catalog.jsonb_array_length(p_records)>100 then raise exception 'Too many records'; end if;
 if exists (select 1 from pg_catalog.jsonb_to_recordset(p_records) as x(updated_at timestamptz) where x.updated_at is null or x.updated_at>now()+interval '1 day') then raise exception 'Invalid timestamp'; end if;
 insert into public.work_records as t(user_id,id,kind,record_date,payload,updated_at,deleted)
 select caller,x.id,x.kind,x.record_date,x.payload,x.updated_at,x.deleted
 from pg_catalog.jsonb_to_recordset(p_records) as x(id text,kind text,record_date date,payload jsonb,updated_at timestamptz,deleted boolean)
 on conflict(user_id,id) do update set kind=excluded.kind,record_date=excluded.record_date,payload=excluded.payload,updated_at=excluded.updated_at,deleted=excluded.deleted
 where excluded.updated_at>t.updated_at or (excluded.updated_at=t.updated_at and excluded.deleted and not t.deleted);
end;
$$;
create or replace function public.merge_app_preferences(p_app_id text,p_settings jsonb)
returns void language plpgsql security invoker set search_path='' as $$
declare caller uuid := auth.uid();
begin
 if caller is null then raise exception 'Authentication required' using errcode='42501'; end if;
 if p_app_id is distinct from 'hibi-log' then raise exception 'Unknown application'; end if;
 if p_settings is null or pg_catalog.jsonb_typeof(p_settings)<>'array' then raise exception 'Invalid settings'; end if;
 if pg_catalog.jsonb_array_length(p_settings)>4 then raise exception 'Too many settings'; end if;
 if exists (select 1 from pg_catalog.jsonb_to_recordset(p_settings) as x(setting_key text,updated_at timestamptz) where x.setting_key is null or x.setting_key not in ('profile','schedule','travel','paid_leave') or x.updated_at is null or x.updated_at>now()+interval '1 day') then raise exception 'Invalid setting'; end if;
 insert into public.app_preferences as t(user_id,app_id,setting_key,payload,updated_at)
 select caller,p_app_id,x.setting_key,x.payload,x.updated_at
 from pg_catalog.jsonb_to_recordset(p_settings) as x(setting_key text,payload jsonb,updated_at timestamptz)
 on conflict(user_id,app_id,setting_key) do update set payload=excluded.payload,updated_at=excluded.updated_at where excluded.updated_at>t.updated_at;
end;
$$;
revoke all on function public.merge_work_records(jsonb) from public,anon,authenticated;
revoke all on function public.merge_app_preferences(text,jsonb) from public,anon,authenticated;
grant execute on function public.merge_work_records(jsonb) to authenticated;
grant execute on function public.merge_app_preferences(text,jsonb) to authenticated;
-- If the dashboard installed the automatic RLS event-trigger helper,
-- keep the trigger but do not expose direct function execution to API users.
do $
begin
 if to_regprocedure('public.rls_auto_enable()') is not null then
  revoke execute on function public.rls_auto_enable() from public,anon,authenticated;
 end if;
end;
$;
commit;
