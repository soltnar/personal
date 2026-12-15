const SABY_AUTH_API=`${SUPABASE_URL}/functions/v1/personnel-saby-auth`;
function getSabySession(){try{const data=JSON.parse(sessionStorage.getItem('personnelSabySession')||'null');if(!data||typeof data.token!=='string'||!data.token.startsWith('ps_')||!Number.isFinite(Date.parse(data.expiresAt))||Date.parse(data.expiresAt)<=Date.now()){sessionStorage.removeItem('personnelSabySession');return null;}return data;}catch{return null;}}
async function getReportSession(){const saby=getSabySession();return saby?{access_token:saby.token,user:{id:`saby:${saby.subject}`}}:supabaseClient?(await supabaseClient.auth.getSession()).data.session:null;}
async function sabyAuthRequest(action,body,admin=false){
  const session=admin?(await supabaseClient.auth.getSession()).data.session:await getReportSession();
  const response=await fetch(`${SABY_AUTH_API}?action=${action}`,{method:body?'POST':'GET',cache:'no-store',headers:{apikey:SUPABASE_PUBLISHABLE_KEY,'Content-Type':'application/json',...(session?{Authorization:`Bearer ${session.access_token}`}:{})},...(body?{body:JSON.stringify(body)}:{})});const result=await response.json();if(!response.ok)throw new Error(result.error||'Ошибка входа Saby');return result;
}
async function signInSaby(){
  try{const verifier=[...crypto.getRandomValues(new Uint8Array(32))].map(b=>b.toString(16).padStart(2,'0')).join('');const verifierHash=[...new Uint8Array(await crypto.subtle.digest('SHA-256',new TextEncoder().encode(verifier)))].map(b=>b.toString(16).padStart(2,'0')).join('');const result=await sabyAuthRequest('start',{verifierHash});sessionStorage.setItem('personnelSabyPending',JSON.stringify({state:result.state,verifier,createdAt:Date.now()}));location.assign(result.url);}catch(e){setSabyApiStatus(e.message,'error');}}
async function signOutSaby(){const token=getSabySession()?.token;sessionStorage.removeItem('personnelSabySession');clearScopedSession();if(supabaseClient)await supabaseClient.auth.signOut();updateRevenueDbButtons();setSabyApiStatus('Вы вышли из аккаунта Saby');if(token)await fetch(`${SABY_AUTH_API}?action=logout`,{method:'POST',headers:{'Content-Type':'application/json',Authorization:`Bearer ${token}`,apikey:SUPABASE_PUBLISHABLE_KEY},body:'{}'}).catch(()=>{});}
const SABY_CALL_CENTRE='Коминтерна 166 CALL CENTRE';
const sabyVenueList=document.getElementById('sabyVenueChecklist');
const sabyGrantForm=document.getElementById('sabyGrantForm');
const sabyAccessUser=document.getElementById('sabyAccessUser');
let sabyGrantsBySubject=new Map();
const sabyRoleOverrides=new Map();

function savedSabyGrants(subject=sabyAccessUser.value){
  return sabyGrantsBySubject.get(subject) ?? new Map();
}

function resetSabyGrantSelection(){
  sabyRoleOverrides.clear();
  const saved=savedSabyGrants();
  for(const input of sabyVenueInputs())input.checked=saved.has(input.value);
  updateSabyGrantSelection();
}

function sabyVenueInputs(){return [...sabyVenueList.querySelectorAll('input')];}
function sabyRoleInputs(){return [...sabyGrantForm.querySelectorAll('[name=sabyRole]')];}
function sabyRoleApplies(role,restaurant){
  return restaurant===SABY_CALL_CENTRE?role!=='hall':role!=='operators';
}
function updateSabyGrantSelection(){
  const venues=sabyVenueInputs().filter(input=>input.checked);
  document.getElementById('sabyVenueCount').textContent=`Выбрано: ${venues.length} из ${sabyVenueInputs().length}`;
  const saved=savedSabyGrants();
  for(const input of sabyRoleInputs()){
    const role=input.value;
    const applicable=venues.filter(venue=>sabyRoleApplies(role,venue.value));
    const granted=applicable.filter(venue=>saved.get(venue.value)?.includes(role)).length;
    input.disabled=!applicable.length;
    input.checked=!input.disabled&&(sabyRoleOverrides.get(role) ?? granted===applicable.length);
    input.indeterminate=!sabyRoleOverrides.has(role)&&granted>0&&granted<applicable.length;
  }
}
function renderSabyVenues(){
  const choices=accessVenues.map(restaurant=>{
    const label=document.createElement('label');
    label.className='restaurantChoice';
    const check=document.createElement('input');
    check.type='checkbox';
    check.value=restaurant;
    check.onchange=updateSabyGrantSelection;
    label.append(check,document.createTextNode(restaurant));
    return label;
  });
  sabyVenueList.replaceChildren(...choices);
  resetSabyGrantSelection();
}

let sabyUsersBySubject = new Map();

async function completeSabyAdminChange(user, hasAssignment, status, message) {
  let result = message;
  if (user?.enabled && !user.staff_employee_id && user.subject.startsWith('presto:') && hasAssignment) {
    status.textContent = 'Проверяем кадровый справочник СБИС…';
    try {
      await sabyAuthRequest('admin', {operation:'bindStaff', subject:user.subject}, true);
      result += ' Карточка привязана. Сотрудник может войти через СБИС.';
    } catch (error) {
      result += ` Автоматическая привязка не завершилась. ${error.message}`;
    }
  }
  await reloadSabyUsers();
  status.textContent = result;
}

function sabyBindingControl(user) {
  const control = document.createElement('div');
  const feedback = document.createElement('div');
  feedback.className = 'hint';
  feedback.setAttribute('role','status');
  if (user.staff_employee_id) {
    control.textContent = 'Кадровая карточка привязана';
    return control;
  }
  const button = document.createElement('button');
  button.type = 'button';
  button.className = 'secondaryBtn';
  button.textContent = 'Проверить карточку СБИС';
  button.disabled = !user.enabled;
  button.onclick = async () => {
    if (!savedSabyGrants(user.subject).size) {
      feedback.textContent = 'Сначала назначьте сотруднику предприятие.';
      return;
    }
    button.disabled = true;
    button.textContent = 'Проверяем карточку…';
    feedback.textContent = 'Ищем сотрудника в кадровом справочнике СБИС.';
    try {
      await sabyAuthRequest('admin', {operation:'bindStaff', subject:user.subject}, true);
      feedback.textContent = 'Кадровая карточка привязана';
      button.remove();
      await reloadSabyUsers();
    } catch (error) {
      feedback.textContent = error.message;
      button.textContent = 'Проверить карточку СБИС';
      button.disabled = false;
    }
  };
  control.append(button,feedback);
  return control;
}

async function reloadSabyUsers(){
  const status=document.getElementById('sabyAdminStatus');
  try{
    const data=await sabyAuthRequest('admin',null,true);const users=document.getElementById('sabyUserList'),select=document.getElementById('sabyAccessUser');const previousUser=select.value;users.replaceChildren();select.replaceChildren();
    document.getElementById('sabyClientId').value=data.config[0]?.client_id||'';
    sabyUsersBySubject = new Map(data.users.map(user=>[user.subject,user]));
    sabyGrantsBySubject=new Map();
    for(const {subject,restaurant,roles} of data.grants){
      if(!roles.length)continue;
      if(!sabyGrantsBySubject.has(subject))sabyGrantsBySubject.set(subject,new Map());
      sabyGrantsBySubject.get(subject).set(restaurant,roles);
    }
    const accounts = new Map();
    for (const user of data.users) {
      const account = document.createElement('div');
      const header = document.createElement('div');
      header.className = 'grantRow';
      const identity = document.createElement('span');
      identity.textContent = `${user.display_name}${user.login?' · '+user.login:''} · ID ${user.subject} · ${user.enabled?'вход разрешён':'ожидает разрешения'}`;
      const button = document.createElement('button');
      button.className = 'secondaryBtn';
      button.textContent = user.enabled ? 'Заблокировать' : 'Разрешить вход';
      button.onclick = async () => {
        button.disabled = true;
        const enabled = !user.enabled;
        try {
          await sabyAuthRequest('admin', {operation:'enable', subject:user.subject, enabled}, true);
          await completeSabyAdminChange({...user,enabled}, savedSabyGrants(user.subject).size>0, status, enabled?'Вход разрешён.':'Вход заблокирован.');
        } catch (error) { status.textContent = error.message; }
        finally { button.disabled = false; }
      };
      header.append(identity, button);
      if (user.subject.startsWith('presto:')) header.append(sabyBindingControl(user));
      account.append(header);
      users.append(account);
      accounts.set(user.subject,account);

      const option = document.createElement('option');
      option.value = user.subject;
      option.textContent = `${user.display_name}${user.login?' ('+user.login+')':''}`;
      select.append(option);
    }
    for (const grant of data.grants) {
      const account = accounts.get(grant.subject);
      const item = document.createElement('div');
      item.className = account ? 'googleGrant' : 'grantRow';
      const description = document.createElement('span');
      description.textContent = `${account?'':grant.subject+' · '}${grant.restaurant} · ${grant.roles.map(role=>roleLabels[role]).join(', ')}`;
      const remove = document.createElement('button');
      remove.className = 'textBtn';
      remove.textContent = 'Отозвать доступ к точке';
      remove.onclick = async () => {
        try {
          await sabyAuthRequest('admin', {operation:'grant', ...grant, roles:[]}, true);
          await reloadSabyUsers();
        } catch (error) { status.textContent = error.message; }
      };
      item.append(description,remove);
      (account || users).append(item);
    }
    if(data.users.some(user=>user.subject===previousUser))select.value=previousUser;
    renderSabyVenues();
    status.textContent=data.config.length?'Параметры Saby сохранены. Адрес возврата указан ниже.':'Сначала настройте интерактивное приложение Saby.';
  }catch(e){status.textContent=e.message;}
}
document.getElementById('sabyLoginBtn').onclick=signInSaby;
document.getElementById('sabyUsersReload').onclick=reloadSabyUsers;
document.getElementById('sabyConfigForm').onsubmit=async(event)=>{event.preventDefault();const secret=document.getElementById('sabyClientSecret');try{await sabyAuthRequest('admin',{operation:'config',clientId:document.getElementById('sabyClientId').value,clientSecret:secret.value},true);secret.value='';await reloadSabyUsers();await updateSabyLoginStatus();}catch(e){document.getElementById('sabyAdminStatus').textContent=e.message;}};
document.getElementById('sabyAllVenues').onclick=()=>{
  for(const input of sabyVenueInputs())input.checked=input.value!=='Фабрика кухни'&&input.value!==SABY_CALL_CENTRE;
  updateSabyGrantSelection();
};
document.getElementById('sabyNoVenues').onclick=()=>{
  for(const input of sabyVenueInputs())input.checked=false;
  updateSabyGrantSelection();
};
sabyAccessUser.onchange=()=>{
  resetSabyGrantSelection();
  document.getElementById('sabyAdminStatus').textContent='';
};
for(const input of sabyRoleInputs()){
  input.onchange=()=>sabyRoleOverrides.set(input.value,input.checked);
}
sabyGrantForm.onsubmit=async(event)=>{
  event.preventDefault();
  const status=document.getElementById('sabyAdminStatus');
  const button=sabyGrantForm.querySelector('[type=submit]');
  const subject=sabyAccessUser.value;
  const saved=savedSabyGrants(subject);
  const venues=sabyVenueInputs().filter(input=>input.checked);
  const roles=sabyRoleInputs().map(input=>input.value);
  const selections=venues.map(({value:restaurant})=>({
    restaurant,
    roles:roles.filter(role=>sabyRoleApplies(role,restaurant)&&
      (sabyRoleOverrides.get(role) ?? saved.get(restaurant)?.includes(role)))
  }));
  if(selections.some(grant=>saved.has(grant.restaurant)&&!grant.roles.length)){
    status.textContent='Чтобы убрать все разделы у предприятия, используйте «Отозвать доступ к точке».';
    return;
  }
  const grants=selections.filter(grant=>grant.roles.length);
  if(!subject||!grants.length){status.textContent='Выберите пользователя, предприятия и разделы.';return;}
  button.disabled=true;
  sabyAccessUser.disabled=true;
  try{
    await sabyAuthRequest('admin',{operation:'grantBatch',subject,grants},true);
    await completeSabyAdminChange(sabyUsersBySubject.get(subject), true, status, `Права сохранены. Предприятий: ${grants.length}.`);
  }catch(error){status.textContent=error.message;}
  finally{button.disabled=false;sabyAccessUser.disabled=false;}
};
async function updateSabyLoginStatus(){try{const status=await sabyAuthRequest('status');document.getElementById('sabyLoginBtn').disabled=!status.configured;document.getElementById('sabySetupHint').hidden=status.configured||!!getSabySession()||!!revenueDbSession;document.getElementById('sabyLoginBtn').title=status.configured?'Войти на странице Saby':'Администратору нужно настроить интерактивное приложение в разделе «Вход Saby»';}catch{document.getElementById('sabyLoginBtn').disabled=true;}}
(async()=>{if(!supabaseClient)return;await updateSabyLoginStatus();const session=await supabaseClient.auth.getSession();document.getElementById('sabySettings').hidden=session.data.session?.user?.email?.toLowerCase()!=='soltnar@gmail.com';updateRevenueDbButtons();const saby=getSabySession();if(saby)setSabyApiStatus(`Saby: ${saby.name}. ${saby.enabled?'Выберите период отчёта.':'Заявка создана. Администратор должен разрешить вход и назначить предприятия.'}`);})();
