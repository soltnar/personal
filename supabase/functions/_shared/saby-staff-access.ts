import { Buffer } from 'node:buffer';
import { request as httpsRequest } from 'node:https';
import { sabyFullName } from './saby-oauth.ts';

const normalize = (value: string) => value.normalize('NFC').trim().replace(/\s+/g, ' ').toLowerCase();
function staffVenueKey(restaurant: string) {
  const name = normalize(restaurant);
  return name === 'гагарина, 35д самурай' ? 'парк швейцария самурай' : name;
}

const moscowDate = () => new Intl.DateTimeFormat('sv-SE', { timeZone: 'Europe/Moscow' }).format(new Date());

function staffDate(value: unknown) {
  if (typeof value !== 'string') return null;
  const match = /^(\d{2})\.(\d{2})\.(\d{4})$/.exec(value.trim());
  if (!match) return null;
  const [, day, month, year] = match;
  const iso = `${year}-${month}-${day}`;
  const parsed = new Date(iso);
  return Number.isFinite(+parsed) && parsed.toISOString().slice(0, 10) === iso ? iso : null;
}

async function staffToken() {
    const credentials = {
      app_client_id: Deno.env.get('SABY_APP_CLIENT_ID'),
      app_secret: Deno.env.get('SABY_APP_SECRET'),
      secret_key: Deno.env.get('SABY_SERVICE_KEY'),
    };
    if (!Object.values(credentials).every(Boolean)) return null;
    const auth = await fetch('https://online.sbis.ru/oauth/service/', {
      method: 'POST', redirect: 'error', signal: AbortSignal.timeout(8000),
      headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(credentials),
    });
    if (!auth.ok) return null;
    const { token } = await auth.json();
    if (typeof token !== 'string' || !token) return null;

  return token;
}

function readStaffPage(token: string, body: string): Promise<unknown> {
  return new Promise((resolve, reject) => {
    const request = httpsRequest('https://online.saby.ru/service/?srv=1', {
      method:'POST', signal:AbortSignal.timeout(20_000),
      headers:{'Content-Type':'application/json; charset=utf-8','Content-Length':Buffer.byteLength(body),'X-SBISAccessToken':token},
    }, response => {
      if (response.statusCode !== 200) {
        response.resume();
        reject(new Error('Кадровый справочник СБИС недоступен.'));
        return;
      }
      const chunks: Buffer[] = [];
      let bytes = 0;
      response.on('data', (chunk: Buffer) => {
        bytes += chunk.length;
        if (bytes > 5_000_000) response.destroy(new Error('Слишком большой ответ кадрового справочника СБИС.'));
        else chunks.push(chunk);
      });
      response.on('error', reject);
      response.on('end', () => {
        try { resolve(JSON.parse(Buffer.concat(chunks).toString('utf8'))); }
        catch { reject(new Error('Некорректный ответ кадрового справочника СБИС.')); }
      });
    });
    request.on('error', () => reject(new Error('Не удалось получить ответ кадрового справочника СБИС.')));
    request.end(body);
  });
}

async function staffRpc(token: string, method: string, params: object) {
  const body = JSON.stringify({jsonrpc:'2.0', method, id:1, params:{'Параметр':params}});
  if (method === 'СБИС.СписокСотрудников') {
    const data = await readStaffPage(token, body) as {error?:unknown; result?:unknown};
    if (data.error || !data.result) throw new Error('Кадровый справочник СБИС не вернул список сотрудников.');
    return data.result;
  }
  const response = await fetch('https://online.saby.ru/service/?srv=1', {
    method: 'POST', redirect: 'error', signal: AbortSignal.timeout(15_000),
    headers: { 'Content-Type': 'application/json; charset=utf-8', 'X-SBISAccessToken': token },
    body,
  });
  if (!response.ok) throw new Error('Кадровый справочник СБИС недоступен.');
  const data = await response.json();
  if (data?.error || !data?.result) throw new Error('Кадровый справочник СБИС не вернул данные.');
  return data.result;
}

export async function findSabyStaffBinding(name: string, restaurants: string[]) {
  const token = await staffToken();
  if (!token) throw new Error('Не удалось подключиться к кадровому справочнику СБИС.');
  const assignedVenues = new Set(restaurants.map(staffVenueKey));
  const matches = new Set<string>();
  const pageSize = 100;
  for (let page = 0; page < 30; page++) {
    const result = await staffRpc(token, 'СБИС.СписокСотрудников', {
      'Фильтр': {'ВернутьУволенных':'Нет'},
      'Навигация': {'РазмерСтраницы':String(pageSize), 'Страница':String(page)},
    });
    const employees = result['Сотрудник'] ?? [];
    if (!Array.isArray(employees)) throw new Error('Некорректный ответ кадрового справочника СБИС.');
    for (const employee of employees) {
      const restaurant = employee['Подразделение']?.['Название'];
      const id = employee['Идентификатор'];
      if (typeof id === 'string' && id && normalize(sabyFullName(employee)) === normalize(name) &&
          typeof restaurant === 'string' && assignedVenues.has(staffVenueKey(restaurant))) matches.add(id);
    }
    const more = result['Навигация']?.['ЕстьЕще'];
    if (more === 'Нет' || (more !== 'Да' && employees.length < pageSize)) {
      if (matches.size !== 1) throw new Error(matches.size ? 'Найдено несколько кадровых карточек с этим ФИО. Привязка не выполнена.' : 'В СБИС не найдена действующая карточка с этим ФИО на назначенной точке.');
      const [employeeId] = matches;
      const result = await staffRpc(token, 'СБИС.ПрочитатьСотрудника', {'Сотрудник':{'Идентификатор':employeeId}});
      const staff = result['Сотрудник'] ?? result;
      const records = (Array.isArray(staff) ? staff : [staff]).filter(employee => employee?.['Идентификатор'] === employeeId);
      const employee = records[0];
      const position = employee?.['Должность']?.['Название'];
      const restaurant = employee?.['Подразделение']?.['Название'];
      if (records.length !== 1 || typeof position !== 'string' || !normalize(position) ||
          typeof restaurant !== 'string' || !assignedVenues.has(staffVenueKey(restaurant)) ||
          !staffMatches(employee,name,[position])) throw new Error('СБИС не подтвердил должность или активность карточки.');
      return {employeeId, position};
    }
  }
  throw new Error('Не удалось проверить весь кадровый справочник СБИС.');
}

function staffMatches(employee: Record<string, any>, name: string, positions: string[]) {
  const today = moscowDate();
  const hired = staffDate(employee['Принят']);
  const dismissal = employee['Уволен'] || employee['ДатаУвольнения'];
  const active = dismissal == null || dismissal === '' || (staffDate(dismissal) || '') > today;
  const position = employee['Должность']?.['Название'];
  return Boolean(hired && hired <= today && active && normalize(sabyFullName(employee)) === normalize(name) &&
    typeof position === 'string' && positions.some(allowed => normalize(allowed) === normalize(position)));
}

export async function hasSabyStaffAccess(subject: string, name: string, rule: { employeeId: unknown; name: unknown; positions: unknown }) {
  if (!/^presto:[1-9]\d*$/.test(subject)) return false;
  try {
    if (typeof rule?.employeeId !== 'string' || !rule.employeeId.trim() ||
        typeof rule.name !== 'string' || normalize(rule.name) !== normalize(name) ||
        !Array.isArray(rule.positions) || !rule.positions.length ||
        !rule.positions.every((position: unknown) => typeof position === 'string' && normalize(position))) return false;

    const token = await staffToken();
    if (!token) return false;
    const data = await staffRpc(token, 'СБИС.ПрочитатьСотрудника', {'Сотрудник':{'Идентификатор':rule.employeeId}});
    const staff = data['Сотрудник'] ?? data;
    const records = Array.isArray(staff) ? staff : [staff];
    const matches = records.filter(employee => employee?.['Идентификатор'] === rule.employeeId);
    if (matches.length !== 1) return false;

    return staffMatches(matches[0], name, rule.positions);
  } catch {
    // Without a verified directory record the request has no staff access.
  }
  return false;
}
