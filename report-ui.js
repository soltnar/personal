const REPORT_API = `${SUPABASE_URL}/functions/v1/personnel-report`;
const roleLabels = { kitchen:"Кухня", hall:"Зал", bar:"Бар", delivery:"Доставка",operators:"Операторы",support:"Мойщики и гардеробщики" };
const roleRevenue = {kitchen:"kitchenRevenue",bar:"barRevenue",hall:"hallRevenue",delivery:"deliveryRevenue",operators:"operatorsRevenue"};
function isProductionEnterprise(row){return row.restaurant==='Фабрика кухни';}
function summarizeReportRevenue(rows){
  const applicable=rows.filter(row=>!isProductionEnterprise(row));
  const known=applicable.filter(row=>Number.isFinite(row.revenue));
  return {known,partial:known.length<applicable.length};
}
async function reportRequest(path="", init={}) {
  const session=await getReportSession();
  if(!session) throw new Error("Войдите через Google или Saby");
  const response=await fetch(REPORT_API+path,{...init,cache:"no-store",signal:AbortSignal.timeout(60000),headers:{Authorization:`Bearer ${session.access_token}`,apikey:SUPABASE_PUBLISHABLE_KEY,"Content-Type":"application/json"}});
  const body=await response.json();
  if(!response.ok) throw new Error(body.error||"Не удалось получить данные");
  return body;
}
async function loadScopedReport() {
  if(!supabaseClient) return;
  const startingSession=await getReportSession();
  const startingUser=startingSession?.user?.id;
  const from=sabyFromInput.value,to=sabyToInput.value;
  if(!from||!to||from>to) return setSabyApiStatus("Проверьте период","error");
  loadSabyBtn.disabled=true;loadSabyBtn.classList.add("is-busy");
  try {
    setSabyApiStatus("Читаем разрешённые данные из базы…","loading");
    const payload=await reportRequest(`?from=${from}&to=${to}`);
    const currentUser=(await getReportSession())?.user?.id;
    if(!startingUser||currentUser!==startingUser) return;
    reportRows=payload.rows;reportAdmin=payload.admin;
    if(typeof setLoadedPeriod==='function')setLoadedPeriod(from,to);
    document.getElementById("accessSettings").hidden=!reportAdmin;
    document.getElementById("forceSyncBtn").hidden=!reportAdmin;
    const restaurants=[...new Set(reportRows.map(r=>r.restaurant))].sort((a,b)=>a.localeCompare(b,"ru"));
    fillMultiSelect(restaurantSelect,restaurants);
    fillMultiSelect(dateSelect,[...new Set(reportRows.map(r=>r.dateIso))].sort());
    document.querySelectorAll('.groupCheck').forEach(input=>{
      const role=Object.keys(roleLabels).find(k=>roleLabels[k]===input.value);
      input.disabled=!reportAdmin&&!reportRows.some(r=>r.allowedRoles.includes(role));
      input.checked=!input.disabled;input.closest('label').hidden=input.disabled;
    });
    if(typeof renderAccessVenues==='function')renderAccessVenues();
    mappedRecords=[];baseRecords=[];
    lastResultRows=calculateScopedRows();renderTable(lastResultRows);
    setSabyApiStatus(`Отчёт из базы · ${from} — ${to} · ${payload.email}`,"success");
    setRevenueDbStatus(payload.deliveryError||"Выработка: ₽ на учитываемую смену. Доставка — только заказы с назначенным курьером.",payload.deliveryError?"error":"success");
    statusEl.textContent="Доступ проверен сервером. Отображаются только разрешённые предприятия и разделы.";
  }catch(error){
    reportRows=[];lastResultRows=[];renderTable([]);
    csvBtn.disabled=true;xlsxBtn.disabled=true;
    setSabyApiStatus(error.message,"error");
  }finally{loadSabyBtn.disabled=false;loadSabyBtn.classList.remove("is-busy");}
}
function calculateScopedRows() {
  const selected=new Set(getSelectedValues(restaurantSelect)),groups=new Set(getCheckedGroups());
  const daily=(reportRows||[]).filter(r=>selected.has(r.restaurant)).map(source=>{
    const row={...source,details:{...source.details},total:0,hasConflict:false};
    for(const [role,label] of Object.entries(roleLabels)) {
      if(!groups.has(label)||!source.allowedRoles.includes(role)){row[role]=null;row.details[role]=[];}
      else row.total+=row[role]||0;
      if(groups.has(label)&&source.allowedRoles.includes(role)&&row.details[role]?.some(p=>p.hasConflict)) row.hasConflict=true;
    }
    row.coverage={};
    for(const role of Object.keys(roleLabels)) row.coverage[role]=productivitySample(row,role);
    return row;
  });
  if(document.getElementById("reportView").value==="daily") return daily;
  const map=new Map();
  for(const row of daily){
    if(!map.has(row.restaurant)) map.set(row.restaurant,{...row,dateIso:"",dailyRows:[],unclassified:[],details:{kitchen:[],hall:[],bar:[],delivery:[],operators:[],support:[]},coverage:Object.fromEntries(Object.keys(roleLabels).map(k=>[k,{revenue:0,shifts:0,covered:0,missing:0,missingShifts:0}])),kitchen:row.kitchen===null?null:0,hall:row.hall===null?null:0,bar:row.bar===null?null:0,delivery:row.delivery===null?null:0,support:row.support===null?null:0,operators:row.operators===null?null:0,hallRevenue:null,operatorsRevenue:null,operatorsOrders:null,revenue:null,kitchenRevenue:null,barRevenue:null,deliveryRevenue:null,deliveryOrders:null,total:0});
    const target=map.get(row.restaurant);target.total+=row.total;target.hasConflict ||= row.hasConflict;
    if(row.kitchenRevenueSource==='unified')target.kitchenRevenueSource='unified';
    target.dailyRows.push(row);
    target.unclassified.push(...(row.unclassified||[]).map(person=>({...person,dateIso:row.dateIso})));
    for(const role of Object.keys(roleLabels)){if(Number.isFinite(row[role]))target[role]+=row[role];target.details[role].push(...(row.details[role]||[]).map(p=>({...p,dateIso:row.dateIso})));}
    for(const field of ['revenue','kitchenRevenue','barRevenue','deliveryRevenue','deliveryOrders','hallRevenue','operatorsRevenue','operatorsOrders']) if(Number.isFinite(row[field])) target[field]=(target[field]??0)+row[field];
    for(const role of Object.keys(roleLabels)) for(const key of ['revenue','shifts','covered','missing','missingShifts']) target.coverage[role][key]+=row.coverage[role][key];
  }
  return [...map.values()];
}
function formatProductivity(row,role) {
  const sample=row.coverage?.[role]||productivitySample(row,role);
  return sample.shifts>0?`${formatMoney(sample.revenue/sample.shifts)} ₽${sample.missing?' *':''}`:"—";
}
function productivitySample(row,role){
  // Production shifts are counted as staffing, never as a revenue gap or a
  // denominator of restaurant productivity (even if a stray revenue row exists).
  if(role==="support"||isProductionEnterprise(row))return {revenue:0,shifts:0,covered:0,missing:0,missingShifts:0};
  const shifts=row[role]||0,revenue=row[roleRevenue[role]];
  const valid=Number.isFinite(revenue)&&shifts>0;
  return {revenue:valid?revenue:0,shifts:valid?shifts:0,covered:valid?1:0,missing:shifts>0&&!Number.isFinite(revenue)?1:0,missingShifts:shifts>0&&!Number.isFinite(revenue)?shifts:0};
}
function roleMetricsHtml(row){
  if(isProductionEnterprise(row))return `<p class="hint">Производство: учитываются сотрудники и смены. Выручка и выработка не применяются.</p><div class="dayMetrics">${Object.entries(roleLabels).filter(([role,label])=>getCheckedGroups().includes(label)&&row.allowedRoles?.includes(role)).map(([role,label])=>`<article><h4>${label}</h4><dl><div><dt>Смены</dt><dd>${formatShift(row[role])}</dd></div></dl></article>`).join('')}</div>`;
  return `<div class="dayMetrics">${Object.entries(roleLabels).filter(([role,label])=>getCheckedGroups().includes(label)&&row.allowedRoles?.includes(role)).map(([role,label])=>{
    const sample=row.coverage?.[role]||productivitySample(row,role),revenue=row[roleRevenue[role]];
    return `<article><h4>${label}</h4><dl><div><dt>${role==='kitchen'?(row.kitchenRevenueSource==='unified'?'Выручка единого склада':'Выручка кухни'):role==='bar'?'Выручка бара':role==='delivery'?'Сумма заказов доставки':role==='operators'?'Сумма заказов сети с самовывозом':role==='hall'?'Выручка без доставки':'Общая выручка'}</dt><dd>${Number.isFinite(revenue)?formatMoney(revenue)+' ₽':'нет данных'}</dd></div><div><dt>Смены</dt><dd>${formatShift(row[role])}</dd></div><div><dt>Выработка</dt><dd>${formatProductivity(row,role)}</dd></div></dl>${sample.missing?`<p class="coverageWarning">Без выручки: ${sample.missing} предприятие-дней / ${formatShift(sample.missingShifts)} смен. В расчёте: ${formatShift(sample.shifts)} смен.</p>`:''}</article>`;
  }).join('')}</div>`;
}
function renderGaps(rows){
  const container=document.getElementById('reportGaps');if(!container)return;
  container.replaceChildren();
  const daily=rows.flatMap(r=>r.dailyRows||[r]);
  const gaps=[];
  for(const row of daily)for(const [role,label] of Object.entries(roleLabels)){
    if(!row.allowedRoles?.includes(role)||!getCheckedGroups().includes(label))continue;
    const sample=row.coverage?.[role]||productivitySample(row,role);
    if(sample.missing)gaps.push({row,role,label,shifts:sample.missingShifts});
  }
  const heading=document.createElement('summary');heading.textContent=`Пропуски выручки — ${gaps.length} записей. Показать предприятия и даты`;container.append(heading);
  if(!gaps.length){const p=document.createElement('p');p.textContent='Пропусков выручки в выбранных разделах со сменами нет.';container.append(p);return;}
  const intro=document.createElement('p');intro.className='hint';intro.textContent='Эти дни не вошли в выработку соответствующей группы. «Открыть день» покажет смены и сотрудников.';container.append(intro);
  const list=document.createElement('div');list.className='gapList';
  gaps.sort((a,b)=>a.row.restaurant.localeCompare(b.row.restaurant,'ru')||a.row.dateIso.localeCompare(b.row.dateIso));
  for(const gap of gaps){
    const item=document.createElement('article');
    const content=document.createElement('div');
    const name=document.createElement('strong');name.textContent=`${gap.row.restaurant} · ${prettyDate(gap.row.dateIso)} · ${gap.label}`;
    const reason=document.createElement('p');reason.textContent=`${formatShift(gap.shifts)} смен · ${gap.role==='kitchen'?'Нет строки выручки кухни':gap.role==='bar'?'Нет строки выручки бара':gap.role==='delivery'?'Нет суммы заказов доставки':'Нет общей выручки за день'}`;
    content.append(name,reason);const button=document.createElement('button');button.type='button';button.className='secondaryBtn';button.textContent='Открыть день';
    button.onclick=()=>{
      if(typeof openWorkspaceDay==='function'){openWorkspaceDay(gap.row.restaurant,gap.row.dateIso);return;}
      const details=[...tableBody.querySelectorAll('.detailsRow')].find(el=>el.dataset.restaurant===gap.row.restaurant&&(!el.dataset.date||el.dataset.date===gap.row.dateIso));
      if(!details)return;details.style.display='';details.previousElementSibling.querySelector('.detailBtn').textContent='Скрыть';
      const target=[...details.querySelectorAll('[data-day]')].find(el=>el.dataset.day===gap.row.dateIso)||details;
      target.scrollIntoView({behavior:'smooth',block:'start'});target.classList.add('gapHighlight');setTimeout(()=>target.classList.remove('gapHighlight'),2500);
    };
    item.append(content,button);list.append(item);
  }
  container.append(list);
}
function renderProductivity(rows) {
  const container=document.getElementById('productivity');if(!container)return;
  container.replaceChildren();
  for(const [role,label] of Object.entries(roleLabels)) {
    if(role==="support"||!getCheckedGroups().includes(label))continue;
    const eligible=rows.filter(r=>!isProductionEnterprise(r)&&r.allowedRoles?.includes(role));
    if(!eligible.length) continue;
    const totals={revenue:0,shifts:0,covered:0,missing:0,missingShifts:0};
    eligible.forEach(r=>{const sample=r.coverage?.[role]||productivitySample(r,role);for(const key of Object.keys(totals))totals[key]+=sample[key];});
    const card=document.createElement('article');card.innerHTML=`<span>${label}</span><strong>${totals.shifts>0?formatMoney(totals.revenue/totals.shifts)+" ₽":"—"}</strong><small>${role==='kitchen'?'Выручка кухни':role==='bar'?'Выручка бара':role==='delivery'?'Сумма заказов доставки':role==='operators'?'Сумма заказов сети с самовывозом':role==='hall'?'Выручка без доставки':'Общая выручка'} / смены ${label.toLowerCase()}</small><p>В расчёте: ${formatShift(totals.shifts)} смен · ${formatMoney(totals.revenue)} ₽</p>${totals.missing?`<p class="coverageWarning">Не включено: ${totals.missing} предприятие-дней, ${formatShift(totals.missingShifts)} смен без выручки.</p>`:''}`;
    container.append(card);
    if(totals.missing){const button=document.createElement('button');button.className='textBtn';button.type='button';button.textContent='Где пропуски?';button.onclick=()=>{if(typeof navigateWorkspace==='function'){navigateWorkspace('quality');showWorkspace('quality');}const gaps=document.getElementById('reportGaps');gaps.open=true;gaps.scrollIntoView({behavior:'smooth',block:'start'});};card.append(button);}
  }
  if(rows.some(isProductionEnterprise)){const note=document.createElement('p');note.className='hint';note.textContent='Фабрика кухни — производство. Её сотрудники и смены учтены в отчёте, но не входят в выработку ресторанов и проверку выручки.';container.append(note);}
  document.getElementById('metricDays').textContent=reportRows?.length?new Set(reportRows.map(r=>r.dateIso)).size:"—";
}
let accessLoadedFor=null,accessPending=null,accessRequestId=0,visibleGoogleGrants=[];
function resetAccessView(){accessLoadedFor=null;accessPending=null;accessRequestId++;visibleGoogleGrants=[];document.getElementById('accessList').replaceChildren();}
function ensureAccessLoaded(){if(!workspaceIsOwner())return;if(accessLoadedFor!==revenueDbSession?.user?.id&&!accessPending)return showAccess();}
async function showAccess(){
  if(!workspaceIsOwner())return;
  const requestId=++accessRequestId,ownerId=revenueDbSession?.user?.id,status=document.getElementById('accessStatus');
  status.textContent='Загружаем пользователей…';
  const task=(async()=>{try{
    const data=await reportRequest('?resource=access');
    if(requestId!==accessRequestId||!workspaceIsOwner()||revenueDbSession?.user?.id!==ownerId)return;
    visibleGoogleGrants=data.grants;accessLoadedFor=ownerId;renderGoogleUsers();
    status.textContent=`Пользователей с назначенным доступом: ${new Set(data.grants.map(grant=>grant.email)).size}`;
  }catch(error){if(requestId===accessRequestId)status.textContent=`Не удалось загрузить назначения: ${error.message}. Нажмите «Обновить».`;}
  finally{if(requestId===accessRequestId)accessPending=null;}})();
  accessPending=task;return task;
}
function renderGoogleUsers(){
  const list=document.getElementById('accessList');list.replaceChildren();
  const search=(document.getElementById('accessUserSearch')?.value||'').trim().toLowerCase(),users=new Map();
  for(const grant of visibleGoogleGrants){if(!grant.email.toLowerCase().includes(search))continue;if(!users.has(grant.email))users.set(grant.email,[]);users.get(grant.email).push(grant);}
  for(const [email,grants] of users){
    const item=document.createElement('article');item.className='googleUser';
    const header=document.createElement('header'),identity=document.createElement('div'),title=document.createElement('strong'),description=document.createElement('p');
    title.textContent=email;description.className='hint';description.textContent=`Google · Предприятий: ${grants.length} · ${[...new Set(grants.flatMap(grant=>grant.roles))].map(role=>roleLabels[role]).join(', ')}`;identity.append(title,description);
    const add=document.createElement('button');add.type='button';add.className='secondaryBtn';add.textContent='Назначить доступ';add.onclick=()=>{const settings=document.getElementById('accessSettings');settings.open=true;document.getElementById('accessEmail').value=email;settings.scrollIntoView({behavior:'smooth',block:'start'});document.getElementById('accessEmail').focus({preventScroll:true});};
    header.append(identity,add);item.append(header);
    const details=document.createElement('details'),summary=document.createElement('summary');summary.textContent='Предприятия и права';details.append(summary);
    for(const grant of grants){const row=document.createElement('div');row.className='googleGrant';const text=document.createElement('span'),name=document.createElement('span'),roles=document.createElement('small');name.textContent=grant.restaurant;roles.textContent=grant.roles.map(role=>roleLabels[role]).join(', ');text.append(name,roles);const revoke=document.createElement('button');revoke.type='button';revoke.className='textBtn dangerAction';revoke.textContent='Отозвать';revoke.setAttribute('aria-label',`Отозвать доступ ${email} к ${grant.restaurant}`);revoke.onclick=async()=>{if(!confirm(`Отозвать доступ ${email} к предприятию «${grant.restaurant}»?`))return;revoke.disabled=true;try{await reportRequest('?resource=access',{method:'POST',body:JSON.stringify({...grant,roles:[]})});await showAccess();}catch(error){document.getElementById('accessStatus').textContent=error.message;revoke.disabled=false;}};row.append(text,revoke);details.append(row);}item.append(details);list.append(item);
  }
  if(!users.size){const p=document.createElement('p');p.className='hint';p.textContent=search?'По этому email назначений нет.':'Google-доступ пока никому не назначен. Добавьте пользователя ниже.';list.append(p);}
}
document.getElementById('accessForm').addEventListener('submit',async(event)=>{event.preventDefault();const status=document.getElementById('accessStatus'),button=event.submitter;try{const roles=[...document.querySelectorAll('[name=accessRole]:checked')].map(i=>i.value),restaurants=[...document.getElementById('accessRestaurant').selectedOptions].map(o=>o.value);if(!roles.length)throw new Error('Выберите хотя бы один раздел');if(!restaurants.length)throw new Error('Выберите хотя бы одно предприятие');if(button)button.disabled=true;await reportRequest('?resource=access',{method:'POST',body:JSON.stringify({email:document.getElementById('accessEmail').value.trim(),restaurants,roles})});status.textContent=`Доступ сохранён для ${restaurants.length} предприятий`;await showAccess();}catch(e){status.textContent=e.message;}finally{if(button)button.disabled=false;}});
document.getElementById('accessReload').addEventListener('click',showAccess);
document.getElementById('accessUserSearch')?.addEventListener('input',renderGoogleUsers);
document.getElementById('reportView').addEventListener('change',()=>{if(reportRows!==null){lastResultRows=calculateScopedRows();renderTable(lastResultRows);}});
document.querySelectorAll('.groupCheck').forEach(i=>i.addEventListener('change',()=>{if(reportRows!==null){lastResultRows=calculateScopedRows();renderTable(lastResultRows);}}));
let installEvent;
let appInstalled=false;
const standaloneDisplay=window.matchMedia?.('(display-mode: standalone)');
function isInstalledApp(){return appInstalled||standaloneDisplay?.matches===true||navigator.standalone===true;}
function syncInstallUI(){
  const installed=isInstalledApp();
  document.getElementById('installApp').hidden=installed;
  document.getElementById('installStatus').hidden=!installed;
  document.getElementById('installHint').textContent=installed?'Вы используете установленное приложение. Для отчётов нужен интернет.':'Установите приложение на телефон или компьютер. Для отчётов нужен интернет.';
}
standaloneDisplay?.addEventListener?.('change',syncInstallUI);
window.addEventListener('appinstalled',()=>{appInstalled=true;installEvent=null;syncInstallUI();});
window.addEventListener('beforeinstallprompt',event=>{event.preventDefault();if(!isInstalledApp())installEvent=event;syncInstallUI();});
document.getElementById('installApp').onclick=async()=>{
  if(isInstalledApp()){syncInstallUI();return;}
  if(installEvent){await installEvent.prompt();installEvent=null;}
  else alert('iPhone: откройте меню «Поделиться» → «На экран Домой». Android: меню браузера → «Установить приложение».');
};
syncInstallUI();
if('serviceWorker' in navigator) navigator.serviceWorker.register('./sw.js').catch(()=>{});

function reportExportData(rows){
  const staffing=['kitchen','hall','bar','delivery'],roles=[...staffing,'operators'];
  const fields=['revenue','kitchenRevenue','barRevenue','deliveryRevenue','deliveryOrders','hallRevenue','operatorsRevenue','operatorsOrders','operators','support'];
  return [["Период / дата","Предприятие",...staffing.map(role=>`${roleLabels[role]}, смены`),"Общая выручка","Выручка кухни","Выручка бара","Сумма доставки","Заказы доставки","Выручка зала без доставки","Сумма заказов сети с самовывозом","Заказы сети с самовывозом","Операторы, смены","Мойщики и гардеробщики, смены",...roles.flatMap(role=>[`${roleLabels[role]} ₽/смену`,`${roleLabels[role]} смен в расчёте`,`${roleLabels[role]} пропущено предприятие-дней`])],...rows.map(row=>[row.dateIso||`${sabyFromInput.value} — ${sabyToInput.value}`,row.restaurant,...staffing.map(role=>row[role]??''),...fields.map(field=>isProductionEnterprise(row)?'':row[field]??''),...roles.flatMap(role=>{if(isProductionEnterprise(row))return ['','',''];const sample=row.coverage?.[role]||productivitySample(row,role);return [sample.shifts>0?sample.revenue/sample.shifts:'',sample.shifts,sample.missing];})])];
}
function exportReportCSV(rows){return reportExportData(rows).map(line=>line.map(value=>`"${String(value).replaceAll('"','""')}"`).join(';')).join('\n');}
function clearScopedSession(){if(typeof clearStaffing==='function')clearStaffing();if(typeof clearPayroll==='function')clearPayroll();reportRows=[];reportAdmin=false;lastResultRows=[];baseRecords=[];mappedRecords=[];revenueRows=[];staffRestaurantMap.clear();if(typeof clearRoleWorkspace==='function')clearRoleWorkspace();renderTable([]);fillMultiSelect(restaurantSelect,[]);document.getElementById('accessSettings').hidden=true;document.getElementById('forceSyncBtn').hidden=true;document.getElementById('accessList').replaceChildren();}
// Clear financial/personnel data whenever a session changes, including logout.
let scopedUserId=revenueDbSession?.user?.id||null;
if(supabaseClient) supabaseClient.auth.onAuthStateChange((_event,session)=>{if(typeof getSabySession==='function'&&getSabySession())return;if((session?.user?.id||null)!==scopedUserId){clearScopedSession();scopedUserId=session?.user?.id||null;}if(typeof syncWorkspaceProfile==='function')syncWorkspaceProfile();});
