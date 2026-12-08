import assert from 'node:assert/strict';
let dismissed=false,position='Управляющий',providerBlocked=false, tokenFormat='form',staffApiAvailable=true;
const subject='presto:123',name='Тест Пользователь';
let administrator=false,grantWrite;
let handler,states=[],users=[],sessions=[],config={client_id:'interactive-test',client_secret:'secret-test'};
globalThis.Deno={env:{get:key=>key==='SUPABASE_URL'?'https://db.test':'server-key'},serve:callback=>{handler=callback;}};
globalThis.fetch=async(url,init={})=>{
  const u=new URL(url);let result;
  if(u.pathname==='/oauth/service/token'){
    assert.equal(init.headers['Content-Type'],'application/x-www-form-urlencoded');assert.equal(init.body.get('client_id'),'interactive-test');assert.equal(init.body.get('client_secret'),'secret-test');
    if(providerBlocked)return new Response('',{status:403});
    if(tokenFormat==='form')return new Response('access_token=saby-secret-token',{headers:{'Content-Type':'application/x-www-form-urlencoded'}});
    result={access_token:'saby-secret-token'};
  }else if(u.pathname==='/oauth/service/'){result={token:'staff-token'};}
  else if(u.pathname==='/service/'){
    const rpc=JSON.parse(init.body);
    if(rpc.method==='СБИС.ПрочитатьСотрудника'){
      assert.equal(init.headers['X-SBISAccessToken'],'staff-token');
      assert.equal(rpc.params.Параметр.Сотрудник.Идентификатор,'staff-1');
      if(!staffApiAvailable)return new Response('',{status:503});
      result={result:{'Сотрудник':[{'Идентификатор':'staff-1','Фамилия':'Тест','Имя':'Пользователь','Принят':'01.01.2020','Уволен':dismissed?'01.01.2021':'','Должность':{'Название':position}}],'Навигация':{'ЕстьЕще':'Нет'}}};
    }else{
      assert.equal(init.headers['X-SBISAccessToken'],'saby-secret-token');
      result={jsonrpc:'2.0',id:rpc.id,result:rpc.id===0?{'Пользователь':{'Фамилия':'Тест','Имя':'Пользователь'}}:123};
    }
  }
  else if(u.pathname==='/auth/v1/user')result={email:administrator?'soltnar@gmail.com':'staff@example.org',email_confirmed_at:'2026-01-01'};
  else if(u.pathname.endsWith('personnel_saby_config'))result=config?[config]:[];
  else if(u.pathname.endsWith('personnel_saby_states')){
    if(init.method==='POST'){const value=JSON.parse(init.body);states.push(value);result=[value];}
    else if(init.method==='DELETE'){
      const matched=states.filter(s=>['state_hash','verifier_hash'].every(key=>!u.searchParams.has(key)||u.searchParams.get(key)==='eq.'+s[key])&&(!u.searchParams.has('expires_at')|| (u.searchParams.get('expires_at').startsWith('gt.')?s.expires_at>u.searchParams.get('expires_at').slice(3):s.expires_at<u.searchParams.get('expires_at').slice(3))));states=states.filter(s=>!matched.includes(s));result=matched;
    }else result=[];
  }else if(u.pathname.endsWith('personnel_saby_users')){
    if(init.method==='POST'){const value={enabled:false,...JSON.parse(init.body)};users.push(value);result=[value];}
    else result=users.filter(user=>!u.searchParams.has('enabled')||user.enabled);
  }else if(u.pathname.endsWith('personnel_saby_access')){grantWrite=JSON.parse(init.body);result=grantWrite;
  }else if(u.pathname.endsWith('personnel_saby_sessions')){
    if(init.method==='POST'){const value=JSON.parse(init.body);sessions.push(value);result=[value];}else result=sessions.filter(row=>u.searchParams.get('token_hash')==='eq.'+row.token_hash);
  }else throw new Error('Unexpected path '+u.pathname);
  return new Response(JSON.stringify(result),{headers:{'Content-Type':'application/json'}});
};
await import('../supabase/functions/personnel-saby-auth/index.ts');
const request=(action,body)=>new Request('https://api.test/auth?action='+action,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(body)});
const {hash}=await import('../supabase/functions/personnel-saby-auth/identity.ts');
const verifier='a'.repeat(64);
let response=await handler(request('start',{verifierHash:await hash(verifier)}));assert.equal(response.status,200);const start=await response.json();
const url=new URL(start.url);assert.equal(url.origin,'https://online.sbis.ru');assert.equal(url.searchParams.get('response_type'),'code');assert(!start.url.includes('secret-test'));
response=await handler(request('exchange',{state:start.state,verifier:'b'.repeat(64),code:'code-test'}));assert.equal(response.status,400);assert.equal(users.length,0);
response=await handler(request('exchange',{state:start.state,verifier,code:'code-test'}));assert.equal(response.status,403);assert.equal(users[0].enabled,false);assert.equal(sessions.length,0);
response=await handler(request('exchange',{state:start.state,verifier,code:'code-test'}));assert.equal(response.status,400);
response=await handler(request('admin',{operation:'enable',subject,enabled:true}));assert.equal(response.status,403);
administrator=true;
const restaurant='Б. Покровская, 59 Самурай';
const callCentre='Коминтерна 166 CALL CENTRE';
const batch=grants=>handler(request('admin',{operation:'grantBatch',subject,grants}));
assert.equal((await batch([{restaurant,roles:['kitchen']},{restaurant:callCentre,roles:['operators']}])).status,200);
assert.deepEqual(grantWrite,[{subject,restaurant,roles:['kitchen']},{subject,restaurant:callCentre,roles:['operators']}]);
const savedGrants=grantWrite;
assert.equal((await batch([{restaurant,roles:['operators']},{restaurant:callCentre,roles:['operators']}])).status,400);
assert.equal(grantWrite,savedGrants);
assert.equal((await batch([{restaurant,roles:['hall']},{restaurant,roles:['kitchen']}])).status,400);
assert.equal((await handler(request('admin',{operation:'grant',subject,restaurant,roles:['operators']}))).status,400);
async function login(){
  const begin=await handler(request('start',{verifierHash:await hash(verifier)}));
  const {state}=await begin.json();
  return handler(request('exchange',{state,verifier,code:'code-test'}));
}
Object.assign(users[0],{enabled:true,staff_employee_id:'staff-1',staff_name:name,staff_positions:['Управляющий']});
tokenFormat='json';
response=await login();assert.equal(response.status,200);
const session=await response.json();assert.equal(session.subject,subject);
assert(!JSON.stringify(sessions).includes(session.token));assert(!JSON.stringify(sessions).includes('saby-secret-token'));
const {readSabyIdentity}=await import('../supabase/functions/personnel-report/identity.ts');
const authorize=()=>readSabyIdentity('Bearer '+session.token);
assert.equal((await authorize()).subject,subject);
position='Кассир';assert.equal(await authorize(),null);assert.equal((await login()).status,403);
position='Управляющий';dismissed=true;assert.equal(await authorize(),null);assert.equal((await login()).status,403);
dismissed=false;staffApiAvailable=false;assert.equal(await authorize(),null);
staffApiAvailable=true;providerBlocked=true;assert.equal((await login()).status,401);
config=null;response=await handler(request('start',{verifierHash:await hash(verifier)}));assert.equal(response.status,409);
console.log('PASS: Saby OAuth, staff access, role changes, dismissal, blocked account and existing sessions');
