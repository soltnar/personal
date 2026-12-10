import { validStaffingConfiguration } from './staffing.mjs';
import { validatePayroll, buildPayroll } from './payroll.mjs';
import { summarizeAttendance, restrictRows, roleKeys } from './engine.mjs';
import { readHistoryMetrics, readPayrollDelivery } from './history.mjs';
import { readSabyIdentity } from './identity.ts';
import { parsePayrollWorkbook } from '../_shared/payroll-workbook.mjs';
import { downloadSabyPayroll } from './payroll-saby.mjs';
const URL_BASE = Deno.env.get('SUPABASE_URL')!;
const KEY = Deno.env.get('SUPABASE_SERVICE_ROLE_KEY')!;
const OWNER = 'soltnar@gmail.com';
const cors = {'Access-Control-Allow-Origin':'https://soltnar.github.io','Access-Control-Allow-Headers':'authorization,apikey,content-type','Access-Control-Allow-Methods':'GET,POST,OPTIONS','Cache-Control':'no-store'};
const json = (data: unknown,status=200)=>new Response(JSON.stringify(data),{status,headers:{...cors,'Content-Type':'application/json'}});
async function db(path:string, init:RequestInit={}) {
  const response=await fetch(`${URL_BASE}/rest/v1/${path}`,{...init,signal:AbortSignal.timeout(20000),headers:{apikey:KEY,Authorization:`Bearer ${KEY}`,'Content-Type':'application/json',Prefer:'return=representation,resolution=merge-duplicates',...init.headers}});
  if(!response.ok) throw new Error('Ошибка чтения базы');
  return response.status===204?[]:await response.json();
}
async function pages(path:string) {
  const rows=[];
  for(let offset=0;offset<100000;offset+=1000){
    const page=await db(`${path}&limit=1000&offset=${offset}`);rows.push(...page);
    if(page.length<1000) return rows;
  }
  throw new Error('Превышен объём отчёта');
}
const payrollCacheDay = new Intl.DateTimeFormat('sv-SE',{timeZone:'Europe/Moscow'});
const payrollRefreshes = new Map<string,Promise<boolean>>();

async function refreshPayroll(month:string) {
  const [snapshot] = await db(`personnel_payroll_months?select=updated_at&month=eq.${month}`);
  const day = payrollCacheDay.format(new Date());
  if (day.slice(0,7) < month || (snapshot && payrollCacheDay.format(new Date(snapshot.updated_at)) >= day)) return false;
  const XLSX = await import('npm:xlsx@0.18.5');
  const workbook = await downloadSabyPayroll(month, (name:string) => Deno.env.get(name));
  const groups = validatePayroll(parsePayrollWorkbook(XLSX.read(workbook,{type:'array',cellStyles:true}), XLSX));
  if (!groups) throw new Error('Invalid Saby payroll workbook');
  const updated_at = new Date().toISOString();
  if (snapshot) {
    const rows = await db(`personnel_payroll_months?month=eq.${month}&updated_at=eq.${encodeURIComponent(snapshot.updated_at)}`,{
      method:'PATCH', body:JSON.stringify({groups,updated_at}),
    });
    return rows.length > 0;
  }
  const rows = await db('personnel_payroll_months?on_conflict=month',{
    method:'POST', headers:{Prefer:'return=representation,resolution=ignore-duplicates'},
    body:JSON.stringify({month,groups,updated_at}),
  });
  return rows.length > 0;
}

function checkPayrollRefresh(month:string) {
  const running = payrollRefreshes.get(month);
  if (running) return running;
  const refresh = refreshPayroll(month).finally(() => payrollRefreshes.delete(month));
  payrollRefreshes.set(month, refresh);
  return refresh;
}

Deno.serve(async(req)=>{
  if(req.method==='OPTIONS') return new Response(null,{headers:cors});
  try {
    const authorization=req.headers.get('authorization')||'';
    if(!authorization.startsWith('Bearer ')) return json({error:'Войдите в приложение'},401);
    const saby=await readSabyIdentity(authorization);
    let email='',admin=false;
    if(authorization.startsWith('Bearer ps_')){
      if(!saby)return json({error:'Вход Saby истёк или ещё не разрешён администратором'},403);
      email=`Saby: ${saby.display_name}`;
    }else{
      const auth=await fetch(`${URL_BASE}/auth/v1/user`,{headers:{authorization,apikey:KEY},signal:AbortSignal.timeout(15000)});
      if(!auth.ok) return json({error:'Сессия истекла'},401);
      const user=await auth.json();
      if(!user.email_confirmed_at) return json({error:'Подтвердите email'},403);
      email=String(user.email||'').trim().toLowerCase();admin=email===OWNER;
    }
    const url=new URL(req.url),resource=url.searchParams.get('resource');
    if(resource==='staffing'){
      if(!admin) return json({error:'Только владелец может редактировать штатку'},403);
      if(req.method==='GET'){
        const [record]=await db('personnel_staffing?id=eq.network&select=configuration,updated_at');
        return json({configuration:record?.configuration??null,version:record?.updated_at??null});
      }
      if(req.method!=='POST') return json({error:'Метод не поддерживается'},405);
      const {configuration,version}=await req.json();
      if(!validStaffingConfiguration(configuration)||(version!==null&&typeof version!=='string'))
        return json({error:'Проверьте нормы и настройки расчёта'},400);
      const [current]=await db('personnel_staffing?id=eq.network&select=configuration,updated_at');
      if((current?.updated_at??null)!==version) return json({error:'Штатка уже обновлена. Загрузите свежую версию перед сохранением.'},409);
      if(current){
        const existing=current.configuration.kitchen.sites;
        for(const name of new Set([...Object.keys(existing),...Object.keys(configuration.kitchen.sites)])){
          const norms=Object.hasOwn(existing,name)?existing[name].norms:Array(7).fill(null);
          if(Object.hasOwn(configuration.kitchen.sites,name)) configuration.kitchen.sites[name].norms=norms;
          else configuration.kitchen.sites[name]=existing[name];
        }
      }
      const updated_at=new Date().toISOString();
      const path=version===null?'personnel_staffing?on_conflict=id':
        `personnel_staffing?id=eq.network&updated_at=eq.${encodeURIComponent(version)}`;
      const records=await db(path,{method:version===null?'POST':'PATCH',
          headers:{Prefer:'return=representation,resolution=ignore-duplicates'},
          body:JSON.stringify({id:'network',configuration,updated_at})});
      if(!records.length) return json({error:'Штатка уже обновлена. Загрузите свежую версию перед сохранением.'},409);
      return json({configuration,version:updated_at});
    }
    if(resource==='payroll'){
      const identity=saby ? `saby:${saby.subject}` : `google:${email}`;
      let scope=['*'];
      if(!admin){
        const [grant]=await db(`personnel_payroll_access?select=identity&identity=eq.${encodeURIComponent(identity)}`);
        if(!grant) return json({error:'Доступ к ФОТ не назначен'},403);
        const points=await db(saby?`personnel_saby_access?select=restaurant&subject=eq.${encodeURIComponent(saby.subject)}`:`personnel_access?select=restaurant&email=eq.${encodeURIComponent(email)}`);
        scope=points.map((row:{restaurant:string})=>row.restaurant).filter((point:string)=>point!=='*');
        if(!scope.length) return json({error:'Доступ к ФОТ не назначен'},403);
      }
      if(req.method==='GET'&&url.searchParams.get('action')==='access') return json({canImport:admin});
      const month=url.searchParams.get('month')||'';
      if(!/^20\d{2}-(0[1-9]|1[0-2])$/.test(month)) return json({error:'Выберите месяц'},400);
      if(req.method==='POST'){
        if(!admin) return json({error:'Импорт доступен владельцу'},403);
        if(url.searchParams.get('action')==='refresh'){
          try { return json({updated:await checkPayrollRefresh(month)}); }
          catch (error) {
            const message = error instanceof Error ? error.message : '';
            const safe = /^(Saby (?:payroll|did not)|Invalid Saby|Ошибка чтения базы|Не удалось определить подразделение|Загрузите Excel|В ведомости|XLSX\.read)/.test(message);
            console.error('Payroll refresh failed:', safe ? message : error instanceof Error ? error.name : 'UnknownError');
            return json({error:'Не удалось обновить ведомость из СБИС'},502);
          }
        }
        const raw=await req.text();
        if(raw.length>2_000_000) return json({error:'Ведомость слишком большая'},413);
        let input;
        try {input=JSON.parse(raw);} catch {return json({error:'Некорректный формат ведомости'},400);}
        const groups=validatePayroll(input?.groups);
        if(!groups) return json({error:'Проверьте строки, суммы и идентификаторы ведомости'},400);
        await db('personnel_payroll_months?on_conflict=month',{method:'POST',body:JSON.stringify({month,groups,updated_at:new Date().toISOString()})});
        return json({ok:true});
      }
      if(req.method!=='GET') return json({error:'Метод не поддерживается'},405);
      const [snapshot]=await db(`personnel_payroll_months?select=groups,updated_at&month=eq.${month}`);
      if(!snapshot) return json({groups:[],canImport:admin});
      const [year,number]=month.split('-').map(Number);
      const count=new Date(Date.UTC(year,number,0)).getUTCDate();
      const from=`${month}-01`,to=`${month}-${count}`;
      const evidenceFrom=new Date(Date.UTC(year,number-2,1)).toISOString().slice(0,10);
      const evidenceTo=new Date(Date.UTC(year,number+1,0)).toISOString().slice(0,10);
      const [days,sales,previousIdentities,nextIdentities]=await Promise.all([
        pages(`attendance_daily_cache?select=work_date,rows&status=eq.ready&work_date=gte.${from}&work_date=lte.${to}&order=work_date.asc`),
        pages(`revenue_entries?select=sale_date,restaurant,revenue&sale_date=gte.${from}&sale_date=lte.${to}&order=sale_date.asc,warehouse_id.asc`),
        pages(`attendance_daily_cache?select=rows&status=eq.ready&work_date=gte.${evidenceFrom}&work_date=lt.${from}&order=work_date.asc`).catch(()=>[]),
        pages(`attendance_daily_cache?select=rows&status=eq.ready&work_date=gt.${to}&work_date=lte.${evidenceTo}&order=work_date.asc`).catch(()=>[])
      ]);
      const groups=buildPayroll(snapshot.groups,days,sales,scope,count,[...previousIdentities,...nextIdentities]);
      let operatorDelivery=null;
      if(groups.some(group=>group.categoryShifts.operators>0||group.employees.some(person=>person.category==='operators'))){
        try{operatorDelivery=await readPayrollDelivery(from,to,key=>Deno.env.get(key));}
        catch{console.error('Не удалось загрузить выручку доставки для ФОТ операторов');}
      }
      return json({groups,operatorDelivery,canImport:admin,updatedAt:snapshot.updated_at});
    }
    if(resource==='access'){
      if(!admin) return json({error:'Только администратор'},403);
      if(req.method==='GET') return json({grants:await pages('personnel_access?select=email,restaurant,roles,updated_at&order=email.asc,restaurant.asc')});
      if(req.method!=='POST') return json({error:'Метод не поддерживается'},405);
      const body=await req.json();
      const target=String(body.email||'').trim().toLowerCase(),restaurant=String(body.restaurant||'').trim();
      const restaurants=body.restaurants===undefined?[restaurant]:body.restaurants;
      if(!/^[a-z0-9._+@-]+$/.test(target)||!target.includes('@')||!Array.isArray(restaurants)||restaurants.length<1||restaurants.length>50||restaurants.some((r:unknown)=>typeof r!=='string'||r.trim().length<3||r.length>200)||!Array.isArray(body.roles)||body.roles.some((r:string)=>!roleKeys.includes(r))||(body.roles.length===0&&restaurants.length!==1)) return json({error:'Проверьте email, предприятия и разделы'},400);
      if(body.roles.length===0) await db(`personnel_access?email=eq.${encodeURIComponent(target)}&restaurant=eq.${encodeURIComponent(restaurant)}`,{method:'DELETE'});
      else await db('personnel_access?on_conflict=email,restaurant',{method:'POST',body:JSON.stringify([...new Set(restaurants.map((r:string)=>r.trim()))].map(name=>({email:target,restaurant:name,roles:[...new Set(body.roles)],updated_at:new Date().toISOString()})))});
      return json({ok:true});
    }
    if(req.method!=='GET') return json({error:'Метод не поддерживается'},405);
    const grants=admin?[]:await db(saby?`personnel_saby_access?select=restaurant,roles&subject=eq.${encodeURIComponent(saby.subject)}`:`personnel_access?select=restaurant,roles&email=eq.${encodeURIComponent(email)}`);
    if(!admin&&!grants.length) return json({error:'Доступ не назначен. Обратитесь к администратору.'},403);
    const from=url.searchParams.get('from')||'',to=url.searchParams.get('to')||'';
    if(!/^\d{4}-\d{2}-\d{2}$/.test(from)||!/^\d{4}-\d{2}-\d{2}$/.test(to)||from>to||(Date.parse(to)-Date.parse(from))/86400000>61) return json({error:'Выберите период до 62 дней'},400);
    const [days,sales]=await Promise.all([
      pages(`attendance_daily_cache?select=work_date,status,rows,updated_at&work_date=gte.${from}&work_date=lte.${to}&order=work_date.asc`),
      pages(`revenue_entries?select=sale_date,restaurant,revenue&sale_date=gte.${from}&sale_date=lte.${to}&order=sale_date.asc,warehouse_id.asc`)
    ]);
    const missing=[];
    for(let d=from;d<=to;d=new Date(Date.parse(d)+86400000).toISOString().slice(0,10)) if(!days.some(day=>day.work_date===d&&day.status==='ready')) missing.push(d);
    if(missing.length) return json({error:`Не готовы дни проходной: ${missing.join(', ')}. Обновите период в настройках.`,missingDates:missing},409);
    let deliveryMetrics=[],deliveryError='',deliveryCompleteDates=[],network=[];
    if(admin||grants.some(grant=>grant.roles.some(role=>['delivery','hall','operators'].includes(role)))){
      try{const history=await readHistoryMetrics(from,to,key=>Deno.env.get(key));deliveryMetrics=history.metrics;deliveryCompleteDates=history.completeDates;network=history.network||[];}
      catch(error){console.error(error);deliveryError='Заказы доставки не загружены. Сумма и количество доставки не рассчитаны. Повторите загрузку отчёта.';}
    }
    const summary=summarizeAttendance(days,sales,deliveryMetrics,network,deliveryCompleteDates);
    for(const row of summary)if(deliveryCompleteDates.includes(row.dateIso)&&row.deliveryOrders===null){row.deliveryOrders=0;row.deliveryRevenue=0;}
    const rows=restrictRows(summary,grants,admin);
    let staffingConfiguration=null;
    try{
      const [record]=await db('personnel_staffing?id=eq.network&select=configuration');
      staffingConfiguration=record?.configuration??null;
    }catch(error){console.error('Staffing configuration unavailable',error);}
    if(staffingConfiguration){
      for(const row of rows){
        row.staffingNorms=Object.fromEntries(['kitchen','hall','delivery']
          .filter(role=>row.allowedRoles.includes(role))
          .map(role=>[role,staffingConfiguration[role]?.sites?.[row.restaurant]?.norms??null]));
      }
    }
    return json({rows,admin,email,deliveryError,generatedAt:new Date().toISOString(),from,to});
  }catch(error){console.error(error);return json({error:'Не удалось получить отчёт. Повторите попытку.'},500);}
});
