export async function exchangeSabyCode(code: string, clientId: string, clientSecret: string) {
  const response = await fetch('https://online.sbis.ru/oauth/service/token', {
    method: 'POST',
    redirect: 'error',
    signal: AbortSignal.timeout(20000),
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ code, client_id: clientId, client_secret: clientSecret }),
  });
  if (!response.ok) return null;
  const mime = response.headers.get('content-type')?.split(';')[0].trim().toLowerCase();
  let token: unknown;
  if (mime === 'application/json') {
    token = (await response.json())?.access_token;
  } else if (mime === 'application/x-www-form-urlencoded') {
    const values = new URLSearchParams(await response.text()).getAll('access_token');
    if (values.length === 1) token = values[0];
  }
  return typeof token === 'string' && token.length <= 8192 && /^[!-~]+$/.test(token) ? token : null;
}

async function rpc(url: string, token: string, payload: object, id: number) {
  const response = await fetch(url, {
    method: 'POST',
    redirect: 'error',
    signal: AbortSignal.timeout(15000),
    headers: { 'Content-Type': 'application/json;charset=utf-8', 'X-SBISAccessToken': token },
    body: JSON.stringify({ jsonrpc: '2.0', ...payload, id }),
  });
  if (!response.ok) return null;
  const data = await response.json();
  return data?.jsonrpc === '2.0' && data.id === id && !('error' in data) ? data.result : null;
}

export function sabyFullName(person: Record<string, unknown>) {
  const parts = ['Фамилия', 'Имя', 'Отчество'].map(key =>
    typeof person[key] === 'string' ? String(person[key]).trim() : '');
  return parts[0] && parts[1] ? parts.filter(Boolean).join(' ') : '';
}

export async function readSabyProfile(token: string) {
  const profile = await rpc('https://online.sbis.ru/service/?srv=1', token, {
    method: 'СБИС.ИнформацияОТекущемПользователе', params: { 'Параметр': {} },
  }, 0);
  const user = profile?.['Пользователь'];
  if (!user || typeof user !== 'object' || Array.isArray(user)) return null;
  const name = sabyFullName(user);
  if (!name) return null;

  // The verified Premium Bonus release uses this Presto RPC with the OAuth token.
  const id = await rpc('https://presto.saby.ru/service/?x_version=26.4239-225.12', token, {
    protocol: 7, method: 'SAP.GetUserIdForEvent', params: {},
  }, 1);
  return Number.isSafeInteger(id) && id > 0 ? { subject: `presto:${id}`, name } : null;
}
