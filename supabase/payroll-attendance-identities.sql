create or replace function public.payroll_attendance_identities(period_start date, month_start date, month_end date, period_end date)
returns jsonb language sql stable security invoker set search_path = '' as $$
  select coalesce(jsonb_agg(jsonb_build_object('person',name,'personId',id)), '[]'::jsonb)
  from (
    select distinct event->>'person' as name, event->>'personId' as id
    from public.attendance_daily_cache as day
    cross join lateral jsonb_array_elements(day.rows) as event
    where day.status = 'ready'
      and day.work_date between period_start and period_end
      and day.work_date not between month_start and month_end
      and nullif(event->>'personId','') is not null
      and nullif(event->>'person','') is not null
  ) as identities
$$;
revoke all on function public.payroll_attendance_identities(date,date,date,date) from public, anon, authenticated;
grant execute on function public.payroll_attendance_identities(date,date,date,date) to service_role;
