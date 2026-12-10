const roles = ['kitchen','hall','delivery'];
const between = (value,min,max) => Number.isFinite(value) && value >= min && value <= max;
const shift = value => value === null || (between(value,0,1000) && Number.isInteger(value*2));
const week = value => Array.isArray(value) && value.length===7 && value.every(shift);

export function validStaffingConfiguration(value) {
  if (!value || typeof value !== 'object' || Array.isArray(value) || Object.keys(value).length !== roles.length) return false;
  return roles.every(role=>{
    const category=value[role];
    if (!category || !between(category.latestWeight,0,1) || !between(category.shiftsPerPerson,1,31) ||
        !Number.isInteger(category.shiftsPerPerson) || typeof category.sites!=='object' ||
        !category.sites || Array.isArray(category.sites)) return false;
    const {lower,upper,sites}=category;
    if (!(lower===null && upper===null) && !(between(lower,1,100000000) && between(upper,lower,100000000))) return false;
    const entries=Object.entries(sites);
    return entries.length<=250 && entries.every(([name,site])=>name.trim().length>0 && name.length<=200 &&
      site && shift(site.minimum) && week(site.dailyMinimums) && week(site.norms));
  });
}
