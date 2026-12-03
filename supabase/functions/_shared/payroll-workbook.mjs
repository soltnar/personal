function payrollAmount(value) {
  if (value == null || value === '') return 0;
  if (typeof value !== 'number' || !Number.isFinite(value)) throw new Error('В ведомости есть некорректная сумма.');
  return Math.round(value * 100);
}

export function parsePayrollWorkbook(book, XLSX) {
  const sheet = book.Sheets[book.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(sheet, {header:1, raw:true, blankrows:true, range:0});
  const header = rows[0] || [];
  const [name, accrual, id, link] = ['Подразделение/ФИО','Начисления','Идентификатор сотрудника','Ссылка на сотрудника'].map(title => header.indexOf(title));
  if ([name, accrual, id].some(column => column < 0) || !sheet['!rows']) {
    throw new Error('Загрузите Excel из отчёта СБИС «Расчётная ведомость» по сотрудникам.');
  }
  const [position, organization] = ['Должность','Организация'].map(title => header.indexOf(title));
  const groups = [];
  let group;
  let unassigned;
  for (const [index, row] of rows.entries()) {
    if (!index || !row.some(value => value != null && value !== '')) continue;
    const level = sheet['!rows'][index]?.level || 0;
    const title = String(row[name] ?? '').trim();
    if (!title) throw new Error(`Не указано подразделение или ФИО в строке ${index + 1}.`);
    if (!level && !row[id]) {
      group = {name:title, accrual:payrollAmount(row[accrual]), employees:[]};
      groups.push(group);
    } else if (row[id] && (group || !level)) {
      const cell = link >= 0 && sheet[XLSX.utils.encode_cell({r:index,c:link})];
      const amount = payrollAmount(row[accrual]);
      if (!level) {
        if (!unassigned) {
          unassigned = {name:'Без подразделения', accrual:0, employees:[]};
          groups.push(unassigned);
        }
        unassigned.accrual += amount;
      }
      const target = level ? group : unassigned;
      target.employees.push({id:String(row[id]), name:title, position:String(row[position] ?? '').trim(), accrual:amount, link:String(cell?.l?.Target || row[link] || '')});
    } else if (!level || !group || row[position] || row[organization]) {
      throw new Error(`Не удалось определить подразделение в строке ${index + 1}.`);
    }
  }
  if (!groups.some(item => item.employees.length)) throw new Error('В ведомости нет строк сотрудников.');
  return groups;
}
