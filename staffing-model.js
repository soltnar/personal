const staffingRoles = ['kitchen', 'hall', 'delivery'];
const staffingWeekdays = ['Пн', 'Вт', 'Ср', 'Чт', 'Пт', 'Сб', 'Вс'];
const staffingRevenue = {kitchen:'kitchenRevenue', hall:'hallRevenue', delivery:'deliveryRevenue'};
const staffingDefaults = {lower:28000, upper:30000, latestWeight:0.5, shiftsPerPerson:15};

function staffingWeekday(date) {
  return (new Date(date + 'T00:00:00Z').getUTCDay() + 6) % 7;
}

function calculateStaffingWeek(rows, dates, role, settings, limits) {
  return staffingWeekdays.map((_, weekday) => {
    const matchingDates = dates.filter(date => staffingWeekday(date) === weekday);
    const actual = rows.filter(row => matchingDates.includes(row.dateIso));
    const samples = actual.filter(row => Number.isFinite(row[staffingRevenue[role]]) && row[staffingRevenue[role]] >= 0);
    const revenues = samples.map(row => row[staffingRevenue[role]]).sort((a,b)=>a-b);
    const median = revenues.length ? (revenues[Math.floor((revenues.length-1)/2)] + revenues[Math.floor(revenues.length/2)])/2 : null;
    const last = samples.find(row=>row.dateIso===matchingDates.at(-1))?.[staffingRevenue[role]];
    const revenue = median === null ? null : median + ((last ?? median) - median) * settings.latestWeight;
    const worked = actual.filter(row=>Number.isFinite(row[role]));
    const average = worked.length ? worked.reduce((sum,row)=>sum+row[role],0)/worked.length : null;
    const usual = average === null ? null : Math.ceil(average*2)/2;
    const supports = (shifts, aboveTarget=false) => samples.some(row =>
      row[role]>0 && row[role]<=shifts && row[staffingRevenue[role]]>=revenue &&
      (!aboveTarget || row[staffingRevenue[role]]/row[role]>settings.upper));
    let shifts = revenue === null || !settings.upper ? null : Math.ceil(revenue/settings.upper*2)/2;
    if (shifts !== null && weekday>=4 && supports(shifts-.5)) shifts -= .5;
    if (shifts !== null && usual !== null && supports(usual,true)) shifts = Math.min(shifts,usual);
    const minimum = limits.dailyMinimums?.[weekday] ?? limits.minimum;
    if (shifts !== null && minimum != null) shifts = Math.max(shifts,minimum);
    return {revenue, average, shifts, productivity:shifts>0?revenue/shifts:null, samples:revenues.length};
  });
}

function calculateStaffingMonth(week, month, shiftsPerPerson) {
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(month) || week.some(day=>day.shifts===null)) return null;
  const [year, number] = month.split('-').map(Number);
  const days = new Date(Date.UTC(year,number,0)).getUTCDate();
  let shifts = 0;
  for (let day=1;day<=days;day++){
    const weekday=(new Date(Date.UTC(year,number-1,day)).getUTCDay()+6)%7;
    shifts += week[weekday].shifts;
  }
  const people = Math.floor(shifts/shiftsPerPerson);
  return {shifts, people, average: people ? shifts/people:null};
}
