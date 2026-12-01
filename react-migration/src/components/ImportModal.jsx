import { useMemo, useState } from 'react';
import { calcRecord } from '../lib/fitnessCore.js';
import { PERIOD_OPTIONS } from '../constants/appConstants.js';
import {
  FIELDS, SCORE_FIELDS, fetchSheetRows, readWorkbookFile, rememberSource, rowsToRecords, workbookRows,
} from '../lib/sheetImport.js';

const PREVIEW_LIMIT = 100;
const importPeriods = PERIOD_OPTIONS.filter(p => !p.startsWith('114'));

export function ImportModal({ defaultPeriod, onImport, onDownloadTemplate, onClose }) {
  const [period, setPeriod] = useState(() =>
    importPeriods.includes(defaultPeriod) ? defaultPeriod : (importPeriods.find(p => p === '115年上半年') || importPeriods[0]));
  const [tab, setTab] = useState('sheet');
  const [url, setUrl] = useState('');
  const [sheetName, setSheetName] = useState('');
  const [workbook, setWorkbook] = useState(null);
  const [fileName, setFileName] = useState('');
  const [wbSheet, setWbSheet] = useState('');
  const [rawRows, setRawRows] = useState(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  const [mode, setMode] = useState('merge');
  const [remember, setRemember] = useState(true);
  const [onlyProblems, setOnlyProblems] = useState(false);

  // 期別變更時重新解析（資料沒有期別欄位時，期別由這裡決定）
  const parsed = useMemo(() => {
    if (!rawRows) return null;
    try { return rowsToRecords(rawRows, period, tab === 'sheet' ? 'sheet' : 'file'); }
    catch (e) { return { fatal: e.message }; }
  }, [rawRows, period, tab]);

  function reset() { setRawRows(null); setError(''); }

  async function handleFetchSheet() {
    reset(); setBusy(true);
    try { setRawRows(await fetchSheetRows({ url, sheet: sheetName.trim() })); }
    catch (e) { setError(e.message); }
    finally { setBusy(false); }
  }

  async function handleFile(file) {
    if (!file) return;
    reset(); setBusy(true); setFileName(file.name);
    try {
      const wb = await readWorkbookFile(file);
      const first = wb.SheetNames.includes('成績輸入') ? '成績輸入' : wb.SheetNames[0];
      setWorkbook(wb); setWbSheet(first);
      setRawRows(workbookRows(wb, first));
    } catch (e) { setError(e.message); setWorkbook(null); }
    finally { setBusy(false); }
  }

  function handleWbSheet(name) {
    setWbSheet(name); setError('');
    setRawRows(workbookRows(workbook, name));
  }

  function handleConfirm() {
    if (!parsed?.records?.length) return;
    const periods = [...new Set(parsed.records.map(r => `${r.year}年${r.semester}`))];
    if (mode === 'replace' && !window.confirm(`將先清除畫面上「${periods.join('、')}」的資料，再匯入 ${parsed.records.length} 筆。確定嗎？`)) return;
    if (tab === 'sheet' && remember) {
      const { year, semester } = parsed.records[0];
      rememberSource({ year, semester, url: url.trim(), sheet: sheetName.trim() });
    }
    onImport(parsed.records, { mode, periods, remembered: tab === 'sheet' && remember });
  }

  const stats = useMemo(() => {
    if (!parsed?.rows) return null;
    const ok = parsed.records.length;
    const errors = parsed.rows.filter(r => r.error).length;
    const warns = parsed.rows.filter(r => !r.error && r.warnings.length).length;
    const periods = [...new Set(parsed.records.map(r => `${r.year}年${r.semester}`))];
    return { ok, errors, warns, periods };
  }, [parsed]);

  const previewRows = useMemo(() => {
    if (!parsed?.rows) return [];
    const list = onlyProblems ? parsed.rows.filter(r => r.error || r.warnings.length) : parsed.rows;
    return list.slice(0, PREVIEW_LIMIT);
  }, [parsed, onlyProblems]);

  return (
    <div className="imp-overlay" onClick={e => { if (e.target === e.currentTarget) onClose(); }}>
      <div className="imp-modal" role="dialog" aria-modal="true" aria-labelledby="imp-title">
        <div className="imp-head">
          <h2 id="imp-title"><i className="ri-upload-cloud-2-line" />匯入成績資料</h2>
          <button className="imp-x" onClick={onClose} aria-label="關閉"><i className="ri-close-line" /></button>
        </div>

        <div className="imp-body">
          {/* 1. 期別 */}
          <div className="imp-step">
            <span className="imp-num">1</span>
            <div className="imp-step-main">
              <label className="imp-label" htmlFor="imp-period">匯入到哪個期別</label>
              <select id="imp-period" value={period} onChange={e => setPeriod(e.target.value)}>
                {importPeriods.map(p => <option key={p}>{p}</option>)}
              </select>
              <p className="imp-hint">如果資料表裡有「期別」或「年度」「上下半年」欄位，會以欄位內容為準。114 年資料已封存，不開放匯入。</p>
            </div>
          </div>

          {/* 2. 來源 */}
          <div className="imp-step">
            <span className="imp-num">2</span>
            <div className="imp-step-main">
              <span className="imp-label">資料來源</span>
              <div className="imp-tabs" role="tablist">
                <button role="tab" aria-selected={tab === 'sheet'} className={tab === 'sheet' ? 'on' : ''} onClick={() => { setTab('sheet'); reset(); }}>
                  <i className="ri-google-line" />Google 試算表
                </button>
                <button role="tab" aria-selected={tab === 'file'} className={tab === 'file' ? 'on' : ''} onClick={() => { setTab('file'); reset(); }}>
                  <i className="ri-file-excel-2-line" />Excel／CSV 檔案
                </button>
              </div>

              {tab === 'sheet' ? (
                <div className="imp-src">
                  <input type="url" placeholder="貼上試算表網址 https://docs.google.com/spreadsheets/d/…" value={url}
                    onChange={e => setUrl(e.target.value)} onKeyDown={e => { if (e.key === 'Enter' && url) handleFetchSheet(); }} />
                  <div className="imp-row">
                    <input type="text" placeholder="分頁名稱（選填，例：115上半年）" value={sheetName} onChange={e => setSheetName(e.target.value)} />
                    <button className="imp-btn dark" onClick={handleFetchSheet} disabled={!url.trim() || busy}>
                      {busy ? '讀取中…' : '讀取試算表'}
                    </button>
                  </div>
                  <p className="imp-hint">試算表需先設定共用：右上「共用」→ 一般存取權改為「知道連結的任何人」→「檢視者」。網址含 <code>#gid=</code> 時會讀那個分頁。</p>
                </div>
              ) : (
                <div className="imp-src">
                  <div className="imp-row">
                    <label className="imp-btn dark imp-file">
                      <i className="ri-folder-open-line" />選擇檔案
                      <input type="file" accept=".xlsx,.xls,.csv" onChange={e => { handleFile(e.target.files[0]); e.target.value = ''; }} />
                    </label>
                    <span className="imp-filename">{fileName || '尚未選擇（.xlsx／.xls／.csv）'}</span>
                    {workbook && workbook.SheetNames.length > 1 && (
                      <select value={wbSheet} onChange={e => handleWbSheet(e.target.value)} aria-label="工作表">
                        {workbook.SheetNames.map(n => <option key={n}>{n}</option>)}
                      </select>
                    )}
                  </div>
                  <p className="imp-hint">欄位順序不拘，系統依表頭名稱辨識。沒有格式可參考時，可先
                    <button className="imp-link" onClick={onDownloadTemplate}>下載匯入範本</button>。
                  </p>
                </div>
              )}
              {error && <div className="imp-alert err"><i className="ri-error-warning-line" />{error}</div>}
            </div>
          </div>

          {/* 3. 預覽 */}
          {parsed && (
            <div className="imp-step">
              <span className="imp-num">3</span>
              <div className="imp-step-main">
                <span className="imp-label">檢查內容</span>
                {parsed.fatal ? (
                  <div className="imp-alert err"><i className="ri-error-warning-line" />{parsed.fatal}</div>
                ) : (<>
                  <div className="imp-stats">
                    <div className="ok"><b>{stats.ok}</b><span>可匯入</span></div>
                    <div className="warn"><b>{stats.warns}</b><span>有提醒</span></div>
                    <div className="bad"><b>{stats.errors}</b><span>無法匯入</span></div>
                    <div><b className="sm">{stats.periods.join('、') || '—'}</b><span>期別</span></div>
                  </div>

                  <details className="imp-map" open={parsed.missing.length > 0}>
                    <summary>欄位對應{parsed.missing.length > 0 && <span className="imp-tag bad">缺 {parsed.missing.join('、')}</span>}</summary>
                    <div className="imp-map-grid">
                      {FIELDS.filter(f => !['period', 'year', 'semester', 'squad'].includes(f.key) || parsed.mapping[f.key] !== undefined).map(f => {
                        const col = parsed.mapping[f.key];
                        return (
                          <div key={f.key} className={col === undefined ? (f.required ? 'miss req' : 'miss') : ''}>
                            <span>{f.label}</span>
                            <b>{col === undefined ? (f.required ? '未找到' : '—') : (parsed.headers[col] || `第 ${col + 1} 欄`)}</b>
                          </div>
                        );
                      })}
                    </div>
                  </details>

                  <div className="imp-row imp-between">
                    <label className="imp-check"><input type="checkbox" checked={onlyProblems} onChange={e => setOnlyProblems(e.target.checked)} />只看有問題的列</label>
                    <span className="imp-hint">顯示前 {Math.min(PREVIEW_LIMIT, previewRows.length)} 列</span>
                  </div>
                  <div className="imp-table">
                    <table>
                      <thead><tr>
                        <th>列</th><th>期別</th><th>大隊</th><th>分隊</th><th>姓名</th><th>性別</th><th>年齡</th>
                        {SCORE_FIELDS.map(f => <th key={f.key}>{f.label}</th>)}
                        <th>總分</th><th>狀態</th>
                      </tr></thead>
                      <tbody>
                        {previewRows.map(({ line, record: r, warnings, error: rowErr }) => {
                          const s = rowErr ? null : calcRecord(r);
                          return (
                            <tr key={line} className={rowErr ? 'bad' : warnings.length ? 'warn' : ''}>
                              <td>{line}</td><td>{r.year}{r.semester?.[0]}</td><td>{r.brigade}</td><td>{r.unit}</td>
                              <td><b>{r.name}</b></td><td>{r.gender}</td><td>{r.age ?? ''}</td>
                              {SCORE_FIELDS.map(f => <td key={f.key}>{r[f.key] ?? ''}</td>)}
                              <td>{s ? <b>{s.total}</b> : ''}</td>
                              <td className="imp-status">{rowErr || (warnings.length ? warnings.join('；') : '✓')}</td>
                            </tr>
                          );
                        })}
                        {!previewRows.length && <tr><td colSpan={9 + SCORE_FIELDS.length} className="imp-empty">沒有符合的列</td></tr>}
                      </tbody>
                    </table>
                  </div>

                  <div className="imp-opts">
                    <label className="imp-check"><input type="radio" name="imp-mode" checked={mode === 'merge'} onChange={() => setMode('merge')} />
                      <span><b>合併</b>：同期別、同分隊、同姓名就更新，其餘新增</span></label>
                    <label className="imp-check"><input type="radio" name="imp-mode" checked={mode === 'replace'} onChange={() => setMode('replace')} />
                      <span><b>取代</b>：先清除這個期別原有資料，再全部匯入</span></label>
                    {tab === 'sheet' && (
                      <label className="imp-check"><input type="checkbox" checked={remember} onChange={e => setRemember(e.target.checked)} />
                        <span>記住這個試算表，這台裝置下次開啟時自動重新讀取</span></label>
                    )}
                  </div>
                </>)}
              </div>
            </div>
          )}
        </div>

        <div className="imp-foot">
          <button className="imp-btn ghost" onClick={onClose}>取消</button>
          <button className="imp-btn primary" onClick={handleConfirm} disabled={!parsed?.records?.length}>
            {parsed?.records?.length ? `確認匯入 ${parsed.records.length} 筆` : '確認匯入'}
          </button>
        </div>
      </div>
    </div>
  );
}
