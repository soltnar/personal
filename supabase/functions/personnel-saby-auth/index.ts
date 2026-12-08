import { hash } from './identity.ts';
import { exchangeSabyCode, readSabyProfile } from '../_shared/saby-oauth.ts';
import { findSabyStaffBinding, hasSabyStaffAccess } from '../_shared/saby-staff-access.ts';
const BASE=Deno.env.get('SUPABASE_URL')!,KEY=Deno.env.get('SUPABASE_SERVICE_ROLE_KEY')!;
const OWNER='soltnar@gmail.com',CALLBACK='https://soltnar.github.io/personal/saby-callback.html';
const cors={'Access-Control-Allow-Origin':'https://soltnar.github.io','Access-Control-Allow-Headers':'authorization,apikey,content-type','Access-Control-Allow-Methods':'GET,POST,OPTIONS','Cache-Control':'no-store'};
const json=(data:unknown,status=200)=>new Response(JSON.stringify(data),{status,headers:{...cors,'Content-Type':'application/json'}});
async function db(path:string,init:RequestInit={}){
  const response=await fetch(`${BASE}/rest/v1/${path}`,{...init,signal:AbortSignal.timeout(15000),headers:{apikey:KEY,Authorization:`Bearer ${KEY}`,'Content-Type':'application/json',Prefer:'return=representation,resolution=merge-duplicates'}});
  if(!response.ok)throw new Error('Ошибка базы авторизации');
  return response.status===204?[]:await response.json();
}
async function owner(req:Request){const auth=await fetch(`${BASE}/auth/v1/user`,{headers:{authorization:req.headers.get('authorization')||'',apikey:KEY}});if(!auth.ok)return false;const user=await auth.json();return user.email_confirmed_at&&String(user.email).toLowerCase()===OWNER;}
const random=()=>[...crypto.getRandomValues(new Uint8Array(32))].map(b=>b.toString(16).padStart(2,'0')).join('');
Deno.serve(async(req)=>{
  if(req.method==='OPTIONS')return new Response(null,{headers:cors});
  try{
    const action=new URL(req.url).searchParams.get('action')||'';
    if(req.method==='GET'&&action==='status'){const configs=await db('personnel_saby_config?id=eq.1&select=client_id');return json({configured:configs.length===1,callback:CALLBACK});}
    if(action==='admin'){
      if(!await owner(req))return json({error:'Только администратор Google'},403);
      if(req.method==='GET')return json({users:await db('personnel_saby_users?select=subject,display_name,login,enabled,last_login_at,staff_employee_id&order=last_login_at.desc&limit=1000'),grants:await db('personnel_saby_access?select=subject,restaurant,roles&limit=1000'),config:await db('personnel_saby_config?id=eq.1&select=client_id'),callback:CALLBACK});
      if(req.method!=='POST')return json({error:'Метод не поддерживается'},405);
      const body=await req.json();
      if(body.operation==='config'){
        if(typeof body.clientId!=='string'||typeof body.clientSecret!=='string'||!body.clientId.trim()||!body.clientSecret.trim()||body.clientId.length>500||body.clientSecret.length>2000)return json({error:'Укажите client_id и client_secret интерактивного приложения Saby'},400);
        await db('personnel_saby_config?on_conflict=id',{method:'POST',body:JSON.stringify({id:1,client_id:body.clientId.trim(),client_secret:body.clientSecret.trim(),updated_at:new Date().toISOString()})});return json({ok:true});
      }
      const subject=String(body.subject||'');
      if(!/^(?:presto:[1-9]\d*|\d+:\d+)$/.test(subject))return json({error:'Некорректный пользователь Saby'},400);
      if(body.operation==='bindStaff'){
        if(!/^presto:[1-9]\d*$/.test(subject)) return json({error:'Сотрудник должен сначала войти через СБИС.'},400);
        const key=encodeURIComponent(subject);
        const [user]=await db(`personnel_saby_users?subject=eq.${key}&select=display_name,enabled,staff_employee_id`);
        if(!user?.enabled) return json({error:'Сначала разрешите вход этому сотруднику.'},409);
        if(user.staff_employee_id) return json({error:'Кадровая карточка уже привязана.'},409);
        const grants=await db(`personnel_saby_access?subject=eq.${key}&select=restaurant`);
        if(!grants.length) return json({error:'Сначала назначьте сотруднику предприятие.'},409);
        let binding;
        try{binding=await findSabyStaffBinding(user.display_name,grants.map((grant:{restaurant:string})=>grant.restaurant));}
        catch(error){return json({error:error instanceof Error?error.message:'Не удалось проверить карточку.'},422);}
        const [occupied]=await db(`personnel_saby_users?staff_employee_id=eq.${encodeURIComponent(binding.employeeId)}&select=subject&limit=1`);
        if(occupied) return json({error:'Кадровая карточка уже привязана к аккаунту.'},409);
        const changed=await db(`personnel_saby_users?subject=eq.${key}&enabled=eq.true&staff_employee_id=is.null&display_name=eq.${encodeURIComponent(user.display_name)}`,{
          method:'PATCH',body:JSON.stringify({staff_employee_id:binding.employeeId,staff_name:user.display_name,staff_positions:[binding.position]}),
        });
        if(changed.length!==1) return json({error:'Настройки аккаунта изменились. Обновите список и повторите.'},409);
        return json({ok:true});
      }
      if(body.operation==='enable'){
        if(typeof body.enabled!=='boolean')return json({error:'Некорректный статус'},400);
        await db(`personnel_saby_users?subject=eq.${encodeURIComponent(subject)}`,{method:'PATCH',body:JSON.stringify({enabled:body.enabled})});
        if(!body.enabled)await db(`personnel_saby_sessions?subject=eq.${encodeURIComponent(subject)}`,{method:'DELETE'});
        return json({ok:true});
      }
      if(body.operation==='grant'||body.operation==='grantBatch'){
        const batch=body.operation==='grantBatch';
        const changes=batch?body.grants:[body];
        if(!Array.isArray(changes)||!changes.length||changes.length>100)return json({error:'Проверьте предприятия и разделы'},400);

        const grants=[];
        const seen=new Set<string>();
        for(const change of changes){
          const restaurant=typeof change?.restaurant==='string'?change.restaurant.trim():'';
          const roles=change?.roles;
          if(restaurant.length<3||restaurant.length>200||seen.has(restaurant)||!Array.isArray(roles)||
             (batch&&!roles.length)||roles.some(role=>!['kitchen','hall','bar','delivery','operators'].includes(role))||
             (restaurant!=='Коминтерна 166 CALL CENTRE'&&roles.includes('operators'))||
             (batch&&restaurant==='Коминтерна 166 CALL CENTRE'&&roles.includes('hall'))){
            return json({error:'Проверьте предприятия и разделы. «Операторы» доступны только для колл-центра.'},400);
          }
          seen.add(restaurant);
          grants.push({subject,restaurant,roles:[...new Set(roles)]});
        }

        if(!batch&&!grants[0].roles.length){
          await db(`personnel_saby_access?subject=eq.${encodeURIComponent(subject)}&restaurant=eq.${encodeURIComponent(grants[0].restaurant)}`,{method:'DELETE'});
        }else{
          await db('personnel_saby_access?on_conflict=subject,restaurant',{method:'POST',body:JSON.stringify(grants)});
        }
        return json({ok:true});
      }
      return json({error:'Неизвестная операция'},400);
    }
    if(req.method!=='POST')return json({error:'Метод не поддерживается'},405);
    const body=await req.json();
    if(action==='logout'){const token=(req.headers.get('authorization')||'').replace(/^Bearer /,'');if(token.startsWith('ps_'))await db(`personnel_saby_sessions?token_hash=eq.${await hash(token)}`,{method:'DELETE'});return json({ok:true});}
    if(action==='start'){
      if(!/^[a-f0-9]{64}$/.test(body.verifierHash||''))return json({error:'Некорректный запрос входа'},400);
      const config=(await db('personnel_saby_config?id=eq.1&select=client_id'))[0];if(!config)return json({error:'Администратор ещё не настроил вход Saby'},409);
      const now=new Date().toISOString();
      const ipHash=await hash(req.headers.get('x-real-ip')||(req.headers.get('x-forwarded-for')||'unknown').split(',')[0].trim());
      const recent=await db(`personnel_saby_states?ip_hash=eq.${ipHash}&expires_at=gt.${encodeURIComponent(now)}&select=state_hash&limit=20`);
      if(recent.length>=20)return json({error:'Слишком много попыток входа. Повторите через пять минут.'},429);
      await db(`personnel_saby_states?expires_at=lt.${encodeURIComponent(now)}`,{method:'DELETE'});
      await db(`personnel_saby_sessions?expires_at=lt.${encodeURIComponent(now)}`,{method:'DELETE'});
      const state=random();await db('personnel_saby_states',{method:'POST',body:JSON.stringify({state_hash:await hash(state),verifier_hash:body.verifierHash,ip_hash:ipHash,expires_at:new Date(Date.now()+300000).toISOString()})});
      const url=new URL('https://online.sbis.ru/oauth/api/token');url.search=new URLSearchParams({client_id:config.client_id,redirect_uri:CALLBACK,response_type:'code',state}).toString();return json({url:url.href,state});
    }
    if(action!=='exchange')return json({error:'Неизвестная операция'},400);
    if(!/^[a-f0-9]{64}$/.test(body.state||'')||!/^[a-f0-9]{64}$/.test(body.verifier||'')||typeof body.code!=='string'||!body.code||body.code.length>4096)return json({error:'Некорректный ответ Saby'},400);
    // Atomic consumption: expired/reused states and another browser's verifier fail closed.
    const states=await db(`personnel_saby_states?state_hash=eq.${await hash(body.state)}&verifier_hash=eq.${await hash(body.verifier)}&expires_at=gt.${encodeURIComponent(new Date().toISOString())}`,{method:'DELETE'});
    if(states.length!==1)return json({error:'Вход истёк или уже использован. Начните заново.'},400);
    const config=(await db('personnel_saby_config?id=eq.1&select=client_id,client_secret'))[0];
    if(!config)return json({error:'Вход Saby не настроен'},409);
    const token=await exchangeSabyCode(body.code,config.client_id,config.client_secret);
    if(!token)return json({error:'Saby не подтвердил вход. Проверьте настройки приложения и адрес возврата.'},401);
    const profile=await readSabyProfile(token);
    if(!profile)return json({error:'Не удалось подтвердить личный аккаунт Saby'},401);
    const {subject,name}=profile;
    const record={subject,display_name:name,login:'',last_login_at:new Date().toISOString()};
    const existing=(await db(`personnel_saby_users?subject=eq.${encodeURIComponent(subject)}&select=enabled,staff_employee_id,staff_name,staff_positions`))[0];
    if(existing)await db(`personnel_saby_users?subject=eq.${encodeURIComponent(subject)}`,{method:'PATCH',body:JSON.stringify(record)});
    else await db('personnel_saby_users',{method:'POST',body:JSON.stringify(record)});
    if(existing?.enabled!==true)return json({error:'Вход подтверждён в Saby. Администратор должен разрешить доступ к отчётам.'},403);
    if(!await hasSabyStaffAccess(subject,name,{ employeeId: existing.staff_employee_id, name: existing.staff_name, positions: existing.staff_positions }))return json({error:'Доступ к отчётам не подтверждён по кадровому справочнику Saby.'},403);
    const session='ps_'+random(),expiresAt=new Date(Date.now()+8*3600000).toISOString();
    await db('personnel_saby_sessions',{method:'POST',body:JSON.stringify({token_hash:await hash(session),subject,expires_at:expiresAt})});
    return json({token:session,subject,name:record.display_name,enabled:true,expiresAt});
  }catch{ return json({error:'Не удалось выполнить вход. Повторите попытку или проверьте настройки Saby.'},500); }
});
