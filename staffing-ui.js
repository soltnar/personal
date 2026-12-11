const staffingElement = id => document.getElementById(id);
const staffingBlankSite = () => ({minimum:null,dailyMinimums:Array(7).fill(null),norms:Array(7).fill(null)});
const staffingState = {role:"kitchen",configuration:null, version:null, rows:[], dates:[], owner:null, pending:null};

function initialStaffingConfiguration() {
  const sites = {};
  for (const [site, norms] of kitchenShiftPlan) {
    sites[site] ??= staffingBlankSite();
    sites[site].norms = staffingWeekdays.map((_,day)=>norms[kitchenPlanColumnByWeekday[(day+1)%7]]);
  }
  return {
    kitchen:{...staffingDefaults,sites},
    hall:{...staffingDefaults,lower:null,upper:null,sites:{}},
    delivery:{...staffingDefaults,lower:null,upper:null,sites:{}},
  };
}

function staffingSelection() {
  const role=staffingState.role;
  const site=staffingElement('staffingSite').value;
  const settings=staffingState.configuration[role];
  return {role,site,settings,limits:settings.sites[site] ?? staffingBlankSite()};
}

function staffingInput(parent, label, value, options, change, showLabel=true) {
  const wrapper=document.createElement('label');
  if(showLabel) wrapper.textContent=label;
  const input=document.createElement('input');
  if(!showLabel) input.placeholder='—';
  input.type='number';
  input.value=value ?? '';
  Object.assign(input,options);
  input.setAttribute('aria-label',label);
  input.addEventListener('input',()=>{
    if(!input.validity.valid) return;
    change(input.value===''?null:input.valueAsNumber);
    staffingElement('staffingSaveStatus').textContent='Есть несохранённые изменения';
    renderStaffingResults();
  });
  wrapper.append(input);
  parent.append(wrapper);
}

function renderStaffing() {
  const {settings, site, limits}=staffingSelection();
  const settingsBox=staffingElement('staffingSettings');
  const minimumBox=staffingElement('staffingMinimum');
  const body=staffingElement('staffingDays');
  settingsBox.replaceChildren();
  minimumBox.replaceChildren();
  body.replaceChildren();
  for (const [key,label,max,step,required] of [
    ['lower','Нижняя цель, ₽/смену',100000000,1,false],
    ['upper','Верхняя цель, ₽/смену',100000000,1,false],
    ['shiftsPerPerson','Мин. смен на человека',31,1,true],
    ['latestWeight','Вес последней недели, %',100,1,true],
  ]) {
    const percent=key==='latestWeight';
    staffingInput(settingsBox,label,percent?settings[key]*100:settings[key],{min:percent?0:1,max,step,required},
      value=>{settings[key]=percent?value/100:value;});
  }
  staffingElement('staffingForm').hidden=!site;
  if(!site) return;
  const edit = change => {settings.sites[site] ??= limits; change(settings.sites[site]);};
  const options={min:0,max:1000,step:.5};
  staffingInput(minimumBox,'Общий минимум смен в день',limits.minimum,options,value=>edit(record=>{record.minimum=value;}));
  for(const [i,day] of staffingWeekdays.entries()){
    const row=body.insertRow();
    const head=document.createElement('th');
    head.scope='row';
    head.textContent=day;
    row.append(head);
    const normCell=staffingCell(row,'Норма');
    if(staffingState.role==='kitchen') normCell.textContent=limits.norms[i]?.toLocaleString('ru-RU')??'—';
    else staffingInput(normCell,day+' норма',limits.norms[i],options,value=>edit(record=>{record.norms[i]=value;}),false);
    staffingInput(staffingCell(row,'Минимум'),day+' минимум',limits.dailyMinimums[i],options,value=>edit(record=>{record.dailyMinimums[i]=value;}),false);
    for(const title of ['Факт, в среднем','Прогноз, ₽','Рекомендация','₽/смену']) staffingCell(row,title);
  }
  renderStaffingResults();
}

function staffingCell(row,label) {
  const cell=row.insertCell();
  cell.dataset.label=label;
  return cell;
}

function renderStaffingResults() {
  if(!staffingState.configuration) return;
  const {role,site,settings,limits}=staffingSelection();
  const rows=staffingState.rows.filter(row=>row.restaurant===site);
  const week=calculateStaffingWeek(rows,staffingState.dates,role,settings,limits);
  const format=(value,digits=1)=>value===null?'—':value.toLocaleString('ru-RU',{maximumFractionDigits:digits});
  for(const [i,row] of [...staffingElement('staffingDays').rows].entries()){
    const day=week[i];
    const values=[day.average,day.revenue,day.shifts,day.productivity];
    values.forEach((value,j)=>{row.cells[j+3].textContent=format(value,j===1||j===3?0:1);});
    row.cells[4].title=day.samples ? 'Дней с выручкой: '+day.samples : 'Нет выручки';
    row.cells[6].classList.toggle('staffingBelowTarget',day.productivity!==null&&settings.lower!==null&&day.productivity<settings.lower);
  }
  const selectedMonth=staffingElement('staffingMonth').value;
  const month=calculateStaffingMonth(week,selectedMonth,settings.shiftsPerPerson);
  const total=staffingElement('staffingMonthTotal');
  total.replaceChildren();
  if(month){
    const cards=document.createElement('dl');
    cards.className='staffingTotals';
    for(const [label,value] of [
      ['Расчётный штат',month.people+' чел.'],
      ['Смены за месяц',format(month.shifts)],
      ['Смены на человека',format(month.average)],
    ]){
      const card=document.createElement('div'), term=document.createElement('dt'), result=document.createElement('dd');
      term.textContent=label;
      result.textContent=value;
      card.append(term,result);
      cards.append(card);
    }
    total.append(cards);
  }else{
    total.textContent='Для расчёта нужны выручка по всем дням недели, верхняя цель и месяц.';
  }
  const overview=staffingElement('staffingOverview');
  overview.replaceChildren();
  const bySite=new Map();
  for(const entry of staffingState.rows){
    if(!bySite.has(entry.restaurant)) bySite.set(entry.restaurant,[]);
    bySite.get(entry.restaurant).push(entry);
  }
  for(const option of staffingElement('staffingSite').options){
    const siteWeek=calculateStaffingWeek(bySite.get(option.value)??[],staffingState.dates,role,settings,settings.sites[option.value]??staffingBlankSite());
    const siteMonth=calculateStaffingMonth(siteWeek,selectedMonth,settings.shiftsPerPerson);
    const revenue=siteWeek.every(day=>day.revenue!==null)?siteWeek.reduce((sum,day)=>sum+day.revenue,0):null;
    const row=overview.insertRow();
    const title=document.createElement('th');
    title.scope='row';
    const button=document.createElement('button');
    button.type='button';
    button.className='staffingSiteLink';
    button.textContent=option.textContent;
    button.onclick=()=>{
      const siteField=staffingElement('staffingSite');
      siteField.value=option.value;
      renderStaffing();
      siteField.focus();
    };
    title.append(button);
    row.append(title);
    const labels=[...staffingWeekdays,'Прогноз за неделю, ₽','Смены за месяц','Штат, чел.'];
    const values=[...siteWeek.map(day=>day.shifts),revenue,siteMonth?.shifts??null,siteMonth?.people??null];
    values.forEach((value,i)=>{staffingCell(row,labels[i]).textContent=format(value,i===7?0:1);});
  }
}

async function loadStaffingHistory() {
  const status=staffingElement('staffingStatus'), button=staffingElement('staffingLoad');
  const end=staffingElement('staffingHistoryEnd').value;
  if(!end) {status.textContent='Выберите последнюю дату истории.';return;}
  const owner=staffingState.owner;
  if(!workspaceIsOwner()||!staffingState.configuration) return;
  const toDate=new Date(end+'T00:00:00Z');
  const dates=Array.from({length:56},(_,i)=>new Date(+toDate-(55-i)*86400000).toISOString().slice(0,10));
  button.disabled=true;
  status.textContent='Загружаем историю смен и выручки…';
  try{
    const data=await reportRequest('?from='+dates[0]+'&to='+end);
    if(owner!==revenueDbSession?.user?.id || !workspaceIsOwner()) return;
    staffingState.dates=dates;
    staffingState.rows=data.rows.map(row=>({
      restaurant:row.restaurant,dateIso:row.dateIso,
      ...Object.fromEntries(staffingRoles.flatMap(role=>[[role,row[role]],[staffingRevenue[role],row[staffingRevenue[role]]]]))
    }));
    const sites=new Set([...staffingElement('staffingSite').options].map(option=>option.value));
    for(const row of staffingState.rows) if(!isProductionEnterprise(row)&&!sites.has(row.restaurant)&&staffingRoles.some(role=>Number.isFinite(row[staffingRevenue[role]]))){
      staffingElement('staffingSite').add(new Option(row.restaurant,row.restaurant));
      sites.add(row.restaurant);
    }
    renderStaffing();
    status.textContent=`${dates[0]} — ${end}.${data.deliveryError?' '+data.deliveryError:''}`;
  }catch(error){status.textContent=error.message;}
  finally{button.disabled=false;}
}

async function openStaffing() {
  if(!workspaceIsOwner()) return;
  const owner=revenueDbSession.user.id;
  if(staffingState.owner===owner&&(staffingState.configuration||staffingState.pending)) return;
  Object.assign(staffingState,{owner,configuration:null,version:null,rows:[],dates:[],pending:true});
  const status=staffingElement('staffingStatus');
  staffingElement('staffingForm').hidden=true;
  status.textContent='Загружаем штатку…';
  try{
    const data=await reportRequest('?resource=staffing');
    if(owner!==revenueDbSession?.user?.id || !workspaceIsOwner()) return;
    staffingState.configuration=data.configuration ?? initialStaffingConfiguration();
    staffingState.version=data.version;
    const sites=[...new Set(staffingRoles.flatMap(role=>Object.keys(staffingState.configuration[role].sites)))].sort((a,b)=>a.localeCompare(b,'ru'));
    staffingElement('staffingSite').replaceChildren(...sites.map(site=>new Option(site,site)));
    const today=new Intl.DateTimeFormat('sv-SE',{timeZone:'Europe/Moscow'}).format(new Date());
    const utc=new Date(today+'T00:00:00Z');
    staffingElement('staffingMonth').value=today.slice(0,7);
    staffingElement('staffingHistoryEnd').value=new Date(+utc-(utc.getUTCDay()||7)*86400000).toISOString().slice(0,10);
    renderStaffing();
    await loadStaffingHistory();
  }catch(error){status.textContent=error.message;}
  finally{if(staffingState.owner===owner) staffingState.pending=null;}
}

function clearStaffing() {
  Object.assign(staffingState,{owner:null,configuration:null,version:null,rows:[],dates:[],pending:null});
  staffingElement('staffingForm').hidden=true;
  staffingElement('staffingSite').replaceChildren();
  staffingElement('staffingStatus').textContent='';
}

staffingElement('staffingLoad').onclick=loadStaffingHistory;
const staffingRoleButtons=[...document.querySelectorAll('[data-staffing-role]')];
for(const button of staffingRoleButtons) button.onclick=()=>{
  staffingState.role=button.dataset.staffingRole;
  for(const tab of staffingRoleButtons) tab.setAttribute('aria-pressed',String(tab===button));
  if(staffingState.configuration) renderStaffing();
};
staffingElement('staffingSite').onchange=renderStaffing;
staffingElement('staffingMonth').onchange=renderStaffingResults;
staffingElement('staffingForm').onsubmit=async event=>{
  event.preventDefault();
  const button=staffingElement('staffingSave'),status=staffingElement('staffingSaveStatus');
  if(!workspaceIsOwner()) return;
  const owner=staffingState.owner;
  button.disabled=true;
  try{
    const data=await reportRequest('?resource=staffing',{method:'POST',body:JSON.stringify({
      configuration:staffingState.configuration,version:staffingState.version
    })});
    if(owner!==staffingState.owner||!workspaceIsOwner()) return;
    staffingState.version=data.version;
    status.textContent='Штатка сохранена. Обновите отчёт для сравнения с новыми нормами.';
  }catch(error){status.textContent=error.message;}
  finally{button.disabled=false;}
};
