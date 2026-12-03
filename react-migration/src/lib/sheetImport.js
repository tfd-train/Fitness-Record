import { gatewayEnabled, gatewaySheet } from './gateway.js';
import * as XLSX from 'xlsx';
import { UNIT_MAP, getAgeGroup, getBrigadeForUnit, getSquadForUnit, parsePeriod, recordPeriodKey } from './fitnessCore.js';

// ── 欄位對應 ────────────────────────────────────────────────
// 依表頭文字自動辨識欄位，不依賴固定欄位順序。順序有意義：先比對到的欄位先佔用該欄。
const norm = h => String(h ?? '').replace(/\s+/g, '').replace(/（/g, '(').replace(/）/g, ')').toLowerCase();

export const FIELDS = [
  { key: 'period', label: '期別', test: h => h.includes('期別') },
  { key: 'year', label: '年度', test: h => h === '年度' || h === '年份' || h === '年' },
  { key: 'semester', label: '上下半年', test: h => /上下半年|半年別|學期/.test(h) },
  { key: 'brigade', label: '大隊', test: h => h.includes('大隊') },
  { key: 'squad', label: '中隊', test: h => h.includes('中隊') },
  { key: 'unit', label: '分隊', required: true, test: h => h.includes('分隊') || h === '單位' },
  { key: 'name', label: '姓名', required: true, test: h => h.includes('姓名') },
  { key: 'gender', label: '性別', required: true, test: h => h.includes('性別') },
  { key: 'age', label: '年齡', required: true, test: h => h.includes('年齡') && !h.includes('層') },
  { key: 'ageGroup', label: '年齡層', test: h => h.includes('年齡層') },
  { key: 'standing_jump', label: '立定跳遠', score: true, test: h => h.includes('立定跳遠') || h === '立跳' },
  { key: 'ball_throw', label: '後拋擲遠', score: true, test: h => h.includes('後拋') },
  { key: 'shuttle_run', label: '折返跑', score: true, test: h => h.includes('折返') },
  { key: 'deadlift', label: '菱形槓硬舉', score: true, test: h => h.includes('硬舉') },
  { key: 'chin_up_sec', label: '懸吊屈體(秒)', score: true, test: h => h.includes('懸吊') && h.includes('秒') },
  { key: 'chin_up_count', label: '懸吊屈體(次)', score: true, test: h => h.includes('懸吊') && !h.includes('秒') },
  { key: 'loaded_walk', label: '負重行走', score: true, test: h => h.includes('負重') },
  { key: 'run_1500', label: '1500跑步', score: true, test: h => h.includes('1500') || h.includes('跑步') },
];
// 顯示順序（比對順序把「秒」放在「次」前面，是為了避免「懸吊屈體(秒)」被當成次數欄）
const SCORE_ORDER = ['standing_jump', 'ball_throw', 'shuttle_run', 'deadlift', 'chin_up_count', 'chin_up_sec', 'loaded_walk', 'run_1500'];
export const SCORE_FIELDS = SCORE_ORDER.map(k => FIELDS.find(f => f.key === k));

const KNOWN_UNITS = new Set(Object.values(UNIT_MAP).flatMap(sq => [...Object.keys(sq), ...Object.values(sq).flat()]));

// 找出表頭列（前 15 列內第一個含「姓名」的列）並對應欄位
export function mapColumns(rows) {
  const headerIdx = rows.slice(0, 15).findIndex(r => (r || []).some(c => norm(c).includes('姓名')));
  if (headerIdx < 0) throw new Error('找不到表頭：前 15 列內沒有「姓名」欄位');
  const headers = (rows[headerIdx] || []).map(norm);
  const used = new Set();
  const mapping = {};
  for (const f of FIELDS) {
    const col = headers.findIndex((h, i) => h && !used.has(i) && f.test(h));
    if (col >= 0) { mapping[f.key] = col; used.add(col); }
  }
  return { headerIdx, mapping, headers: rows[headerIdx].map(h => String(h ?? '').trim()) };
}

function toNum(v) {
  const s = String(v ?? '').trim().replace(/,/g, '');
  if (!s) return null;
  const mmss = s.match(/^(\d{1,2})[:：'′](\d{1,2})(?:["″])?$/); // 7:30 / 7'30" → 秒
  if (mmss) return Number(mmss[1]) * 60 + Number(mmss[2]);
  const n = Number.parseFloat(s);
  return Number.isNaN(n) ? null : n;
}

function toGender(v) {
  const s = String(v ?? '').trim().toUpperCase();
  if (['男', 'M', 'MALE', '1'].includes(s)) return '男';
  if (['女', 'F', 'FEMALE', '2'].includes(s)) return '女';
  return '';
}

function rowPeriod(row, mapping, fallback) {
  if (mapping.period !== undefined) {
    const s = String(row[mapping.period] ?? '').replace(/\s/g, '');
    const y = s.match(/(\d{3})/)?.[1];
    const sem = s.includes('下') ? '下半年' : s.includes('上') ? '上半年' : '';
    if (y && sem) return { year: y, semester: sem };
  }
  const y = mapping.year !== undefined ? String(row[mapping.year] ?? '').match(/(\d{3})/)?.[1] : '';
  const semRaw = mapping.semester !== undefined ? String(row[mapping.semester] ?? '') : '';
  const sem = semRaw.includes('下') ? '下半年' : semRaw.includes('上') ? '上半年' : '';
  return { year: y || fallback.year, semester: sem || fallback.semester };
}

/**
 * 把試算表的二維陣列轉成成績紀錄。
 * @returns {{ records, rows: [{record, warnings, error}], mapping, headers, missing }}
 */
const AGE_GROUPS = ['20-29', '30-39', '40-49', '50+'];
function toAgeGroup(v) {
  const s = String(v ?? '').replace(/\s/g, '').replace(/[～~–—]/g, '-').replace('以上', '+');
  return AGE_GROUPS.find(g => s === g || s.startsWith(g.replace('+', ''))) || '';
}

// allowArchived：設定檔登記的資料來源可載入 114 年（已封存）資料；手動匯入則一律擋下
export function rowsToRecords(rows, period, source = 'import', { allowArchived = false } = {}) {
  const fallback = parsePeriod(period);
  const { headerIdx, mapping, headers } = mapColumns(rows);
  const missing = FIELDS.filter(f => f.required && mapping[f.key] === undefined).map(f => f.label);
  if (mapping.name === undefined) throw new Error('找不到「姓名」欄位');
  if (!SCORE_FIELDS.some(f => mapping[f.key] !== undefined)) throw new Error('找不到任何成績欄位（立定跳遠、後拋擲遠、折返跑…）');

  const out = [];
  const seen = new Map();
  for (let i = headerIdx + 1; i < rows.length; i++) {
    const row = rows[i] || [];
    const get = k => (mapping[k] === undefined ? '' : String(row[mapping[k]] ?? '').trim());
    const name = get('name');
    if (!name || name === '姓名' || name.startsWith('【') || name.startsWith('範例')) continue; // 空白列、重複表頭、說明列

    const warnings = [];
    const { year, semester } = rowPeriod(row, mapping, fallback);
    let unit = get('unit');
    let brigade = get('brigade');
    // 單位欄寫「第一大隊」或「大隊本部」者為大隊本部人員，比照 114 年資料格式存成 unit/squad = 大隊本部
    const isHQ = unit === '大隊本部' || Object.prototype.hasOwnProperty.call(UNIT_MAP, unit);
    if (isHQ) { if (unit !== '大隊本部') brigade = brigade || unit; unit = '大隊本部'; }
    brigade = brigade || getBrigadeForUnit(unit);
    const squad = isHQ ? '大隊本部' : (get('squad') || getSquadForUnit(unit) || (unit.endsWith('中隊') ? unit : ''));
    const gender = toGender(get('gender'));
    const ageNum = Number.parseInt(get('age'), 10);
    const age = Number.isNaN(ageNum) ? null : ageNum;

    const record = {
      year, semester, brigade, squad, unit, name,
      gender: gender || '男',
      // 有年齡就依年齡分組；沒有年齡時採用表上的「年齡層」
      age, ageGroup: age !== null ? getAgeGroup(age) : (toAgeGroup(get('ageGroup')) || getAgeGroup(age)),
      source,
    };
    for (const f of SCORE_FIELDS) record[f.key] = toNum(get(f.key));

    let error = '';
    if (!year || !semester) error = '無法判斷期別';
    else if (year === '114' && !allowArchived) error = '114年資料已封存，不可匯入';
    if (!unit) warnings.push('缺分隊');
    else if (!KNOWN_UNITS.has(unit)) warnings.push(`「${unit}」不在單位清單`);
    if (!brigade) warnings.push('缺大隊');
    if (!gender) warnings.push(get('gender') ? `性別「${get('gender')}」無法辨識，暫以男計` : '缺性別，暫以男計');
    if (age === null) warnings.push(toAgeGroup(get('ageGroup')) ? `缺年齡，依年齡層 ${record.ageGroup} 換算` : '缺年齡，暫以 20-29 換算');
    if (SCORE_FIELDS.every(f => record[f.key] === null)) warnings.push('沒有任何成績');

    const key = `${year}|${semester}|${unit}|${name}`;
    if (seen.has(key)) warnings.push(`與第 ${seen.get(key)} 列重複，以此列為準`);
    seen.set(key, i + 1);

    out.push({ line: i + 1, record, warnings, error });
  }
  const records = [...new Map(out.filter(r => !r.error).map(r => [`${r.record.year}|${r.record.semester}|${r.record.unit}|${r.record.name}`, r.record])).values()];
  return { records, rows: out, mapping, headers, missing };
}

// ── 讀取來源 ────────────────────────────────────────────────
export function parseSheetUrl(input) {
  const s = String(input || '').trim();
  const id = s.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/)?.[1] || (/^[a-zA-Z0-9_-]{30,}$/.test(s) ? s : '');
  const gid = s.match(/[#&?]gid=(\d+)/)?.[1] || '';
  return { id, gid };
}

export async function fetchSheetRows({ url, sheet }) {
  const { id, gid } = parseSheetUrl(url);
  if (!id) throw new Error('看不懂這個網址，請貼上 Google 試算表的網址');
  if (gatewayEnabled()) {
    try { return await gatewaySheet({ id, gid, sheet }); }
    catch (e) { if (e.code) throw e; /* 非白名單等閘道錯誤：退回直接讀取公開試算表 */ }
  }
  const p = new URLSearchParams({ tqx: 'out:csv', headers: '1' });
  if (sheet) p.set('sheet', sheet);
  else if (gid) p.set('gid', gid);
  let text;
  try {
    const resp = await fetch(`https://docs.google.com/spreadsheets/d/${id}/gviz/tq?${p}`);
    if (!resp.ok) throw new Error(String(resp.status));
    text = await resp.text();
  } catch {
    throw new Error('讀不到試算表：請確認共用設定為「知道連結的任何人 → 檢視者」，以及網址、分頁名稱正確');
  }
  if (/^\s*</.test(text)) throw new Error('讀不到試算表：請確認共用設定為「知道連結的任何人 → 檢視者」');
  const wb = XLSX.read(text, { type: 'string', raw: true });
  return XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '', raw: false });
}

export function readWorkbookFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = e => {
      try { resolve(XLSX.read(e.target.result, { type: 'array' })); }
      catch (err) { reject(new Error('無法讀取檔案：' + err.message)); }
    };
    reader.onerror = () => reject(new Error('無法讀取檔案'));
    reader.readAsArrayBuffer(file);
  });
}

export function workbookRows(wb, sheetName) {
  const ws = wb.Sheets[sheetName] || wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: false });
}

// 依「期別＋分隊＋姓名」合併；mode='replace' 時先清掉匯入資料涵蓋的期別
export function mergeImported(current, incoming, mode = 'merge') {
  const periods = new Set(incoming.map(recordPeriodKey));
  const base = mode === 'replace' ? current.filter(r => !periods.has(recordPeriodKey(r))) : [...current];
  const k = r => `${r.year}|${r.semester}|${r.unit}|${r.name}`;
  const index = new Map(base.map((r, i) => [k(r), i]));
  let added = 0, updated = 0;
  for (const rec of incoming) {
    const i = index.get(k(rec));
    if (i !== undefined) { base[i] = { ...rec, id: base[i].id }; updated++; }
    else { index.set(k(rec), base.length); base.push({ ...rec, id: crypto.randomUUID() }); added++; }
  }
  return { records: base, added, updated };
}

// ── 自動載入：設定檔 + 本機記住的試算表 ──────────────────────
const LOCAL_KEY = 'fitness_sheet_sources';
export function getLocalSources() {
  try { return JSON.parse(localStorage.getItem(LOCAL_KEY) || '[]'); } catch { return []; }
}
export function rememberSource(src) {
  const list = getLocalSources().filter(s => !(s.url === src.url && (s.sheet || '') === (src.sheet || '')));
  list.push(src);
  try { localStorage.setItem(LOCAL_KEY, JSON.stringify(list)); } catch {}
}
export function forgetSource(src) {
  const list = getLocalSources().filter(s => !(s.url === src.url && (s.sheet || '') === (src.sheet || '')));
  try { localStorage.setItem(LOCAL_KEY, JSON.stringify(list)); } catch {}
}

export async function loadSheetSources(sources) {
  const results = await Promise.allSettled(sources.map(async src => {
    const rows = await fetchSheetRows(src);
    return rowsToRecords(rows, `${src.year}年${src.semester}`, 'sheet', { allowArchived: true }).records;
  }));
  const records = [];
  const errors = [];
  results.forEach((r, i) => {
    if (r.status === 'fulfilled') records.push(...r.value);
    else errors.push(`${sources[i].year}年${sources[i].semester}：${r.reason?.message || r.reason}`);
  });
  return { records: records.map(r => ({ ...r, id: `sheet:${r.year}|${r.semester}|${r.unit}|${r.name}` })), errors };
}
