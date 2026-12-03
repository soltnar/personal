import { get } from 'node:https';
import template from './payroll-export-template.mjs';

function setField(record, field, value) {
  record.d[record.s.findIndex(column => column.n === field)] = value;
}

async function requestStage(request, url, options, stage) {
  try {
    return await request(url, options);
  } catch (error) {
    const reason = error?.name === 'TimeoutError' ? 'timed out' : 'failed';
    throw new Error(`Saby payroll ${stage} ${reason}`);
  }
}

export async function downloadSabyPayroll(month, env, request = fetch) {
  const signal = AbortSignal.timeout(50_000);
  const credentials = {
    app_client_id: env('SABY_APP_CLIENT_ID'),
    app_secret: env('SABY_APP_SECRET'),
    secret_key: env('SABY_SERVICE_KEY'),
  };
  if (Object.values(credentials).some(value => !value)) throw new Error('Saby payroll authorization is unavailable');
  const auth = await requestStage(request, 'https://online.sbis.ru/oauth/service/', {
    method: 'POST', signal, redirect: 'error',
    headers: {'Content-Type': 'application/json'}, body: JSON.stringify(credentials),
  }, 'authorization');
  if (!auth.ok) throw new Error('Saby payroll authorization failed');
  const {token} = await auth.json();
  if (typeof token !== 'string' || !token) throw new Error('Saby did not return an access token');

  const [year, number] = month.split('-').map(Number);
  const last = new Date(Date.UTC(year, number, 0)).getUTCDate();
  const body = structuredClone(template);
  setField(body.params.Filter, 'Period', [month + '-01', month + '-' + last]);
  setField(body.params.Filter, 'PrefetchSessionId', crypto.randomUUID());
  setField(body.params.Options, 'FileName', 'Расчётная ведомость ' + month);
  setField(body.params.Options, 'LongOperationToken', crypto.randomUUID());
  const headers = {'X-SBISAccessToken': token};
  const result = await requestStage(request, 'https://online.saby.ru/service/', {
    method: 'POST', signal, redirect: 'error',
    headers: {...headers, 'Content-Type': 'application/json;charset=UTF-8',
      'X-CalledMethod': body.method, 'X-OriginalMethodName': btoa(body.method),
      'X-Requested-With': 'XMLHttpRequest'},
    body: JSON.stringify(body),
  }, 'export');
  if (!result.ok) throw new Error('Saby payroll export failed');
  const {result: fileId, error} = await result.json();
  if (error || typeof fileId !== 'string' || !/^[a-z0-9]{42}$/i.test(fileId)) {
    throw new Error('Saby did not return a payroll export identifier');
  }
  const query = new URLSearchParams({
    id: '0', method: 'FileTransfer.Download', protocol: '6',
    params: btoa(JSON.stringify({id: fileId, storage: 'excel'})),
  });
  const url = 'https://online.saby.ru/file-transfer/service/?' + query;
  return new Promise((resolve, reject) => {
    const req = get(url, {headers: {...headers, 'Accept-Encoding': 'identity'}, signal}, response => {
      const length = Number(response.headers['content-length']);
      if (response.statusCode !== 200 || length > 10_000_000) {
        response.destroy();
        reject(new Error('Saby payroll download failed'));
        return;
      }
      const chunks = [];
      let bytes = 0;
      response.on('data', chunk => {
        bytes += chunk.length;
        if (bytes > 10_000_000 || (length && bytes > length)) {
          response.destroy(new Error('Saby payroll download exceeds its declared size'));
        } else {
          chunks.push(chunk);
        }
      });
      response.on('error', reject);
      response.on('end', async () => {
        if (length && length !== bytes) {
          reject(new Error('Saby payroll download is incomplete'));
          return;
        }
        try { resolve(new Uint8Array(await new Blob(chunks).arrayBuffer())); }
        catch (error) { reject(error); }
      });
    });
    req.on('error', reject);
  });
}
