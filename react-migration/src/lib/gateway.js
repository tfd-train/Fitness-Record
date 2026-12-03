// 資料閘道：所有成績經 Google Apps Script 讀取，須附通關密碼
import { DATA_API } from '../config/dataSources.js';

const KEY = 'fitPw';
let pw = '';
try { pw = sessionStorage.getItem(KEY) || ''; } catch {}

export const gatewayEnabled = () => !!DATA_API;
export const hasSession = () => !!pw;

const MSG = {
  badpw: '通關密碼錯誤',
  locked: '錯誤次數過多，請 5 分鐘後再試',
  nopw: '閘道尚未設定通關密碼，請聯絡管理者',
};

export async function apiCall(body, password = pw) {
  let r;
  try {
    r = await fetch(DATA_API, { method: 'POST', body: JSON.stringify({ ...body, pw: password }) });
  } catch {
    throw Object.assign(new Error('無法連線到資料閘道，請檢查網路'), { code: 'network' });
  }
  let j;
  try { j = await r.json(); } catch { throw Object.assign(new Error(`資料閘道回應異常（HTTP ${r.status}）`), { code: 'http' }); }
  // 已登入但密碼被管理者更換：清除登入狀態，回到登入頁
  if (!j.ok && j.error === 'badpw' && body.action !== 'login') { logout(); location.reload(); }
  if (!j.ok) throw Object.assign(new Error(MSG[j.error] || j.msg || j.error || '驗證失敗'), { code: j.error });
  return j;
}

export async function login(password) {
  await apiCall({ action: 'login' }, password);
  pw = password;
  try { sessionStorage.setItem(KEY, password); } catch {}
}

export function logout() {
  pw = '';
  try { sessionStorage.removeItem(KEY); sessionStorage.removeItem('fitness_records'); } catch {}
}

// 讀取單一試算表分頁，回傳二維陣列（與 XLSX sheet_to_json header:1 相同格式）
export async function gatewaySheet({ id, gid, sheet }) {
  const j = await apiCall({ action: 'data', sources: [{ id, gid, sheet }] });
  const s = j.sheets?.[0];
  if (!s || s.error) throw new Error(s?.error || '閘道沒有回傳資料');
  return s.values || [];
}
