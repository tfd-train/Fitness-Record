import { useEffect, useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  BRIGADES, DEFAULT_PERIOD,
  calcRecord, getSquadForUnit, parsePeriod, recordPeriodKey,
} from './lib/fitnessCore.js';
import { getLocalSources, loadSheetSources, mergeImported } from './lib/sheetImport.js';
import { SHEET_SOURCES } from './config/dataSources.js';
import { pages, PAGE_SIZE, SCORE_COLS } from './constants/appConstants.js';
import { useLocalRecords, readCachedRecords } from './hooks/useLocalRecords.js';
import { gatewayEnabled, hasSession, login, logout } from './lib/gateway.js';
import { FilterBar } from './components/FilterBar.jsx';
import { ScoreBadge, PassBadge } from './components/badges.jsx';
import { Pagination } from './components/Pagination.jsx';
import { RadarChart, BarChart } from './components/Charts.jsx';
import { ExportModal } from './components/ExportModal.jsx';
import { ImportModal } from './components/ImportModal.jsx';
import { TrainingPage } from './pages/TrainingPage.jsx';
import { DashboardPage } from './pages/DashboardPage.jsx';
import { RecordsPage } from './pages/RecordsPage.jsx';
import { ResultsPage } from './pages/ResultsPage.jsx';
import { AnalysisPage } from './pages/AnalysisPage.jsx';

const ADMIN_HASH = '26cf2694d4491516004b9bc45b193aed9eed19b09e038034ab19be2c39a9647b'; // SHA-256('tfdtrain')
async function sha256Hex(text) {
  const buf = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(text));
  return [...new Uint8Array(buf)].map(b => b.toString(16).padStart(2, '0')).join('');
}

// ── 通關密碼登入頁（設定資料閘道後才會出現）──────────────────
function LoginGate({ onOk }) {
  const [pw, setPw] = useState('');
  const [err, setErr] = useState('');
  const [busy, setBusy] = useState(false);
  async function submit(e) {
    e.preventDefault();
    if (!pw.trim() || busy) return;
    setBusy(true); setErr('');
    try { await login(pw.trim()); onOk(); }
    catch (ex) { setErr(ex.message); setPw(''); }
    finally { setBusy(false); }
  }
  return (
    <div style={{ minHeight: '100vh', display: 'grid', placeItems: 'center', background: '#f1f5f9', padding: 16 }}>
      <form onSubmit={submit} style={{ width: '100%', maxWidth: 360, background: '#fff', borderRadius: 12, padding: '28px 24px', boxShadow: '0 10px 30px rgba(15,23,42,.12)' }}>
        <div style={{ textAlign: 'center', marginBottom: 18 }}>
          <i className="ri-shield-keyhole-line" style={{ fontSize: 36, color: '#dc2626' }}></i>
          <h2 style={{ margin: '6px 0 4px', fontSize: 18 }}>常訓體能成績管理系統</h2>
          <p style={{ margin: 0, fontSize: 13, color: '#64748b' }}>請輸入通關密碼以讀取體能測驗成績</p>
        </div>
        <input type="password" autoFocus autoComplete="current-password" aria-label="通關密碼" placeholder="通關密碼"
          value={pw} onChange={e => setPw(e.target.value)}
          style={{ width: '100%', boxSizing: 'border-box', padding: '10px 12px', border: '1px solid #cbd5e1', borderRadius: 8, fontSize: 15 }} />
        {err && <div role="alert" style={{ color: '#dc2626', fontSize: 13, marginTop: 8 }}>{err}</div>}
        <button type="submit" disabled={busy}
          style={{ width: '100%', marginTop: 14, padding: '10px 12px', border: 0, borderRadius: 8, background: busy ? '#94a3b8' : '#dc2626', color: '#fff', fontSize: 15, cursor: busy ? 'default' : 'pointer' }}>
          {busy ? '驗證中…' : '登入'}
        </button>
      </form>
    </div>
  );
}

export function App() {
  const [authed, setAuthed] = useState(() => !gatewayEnabled() || hasSession());
  if (!authed) return <LoginGate onOk={() => setAuthed(true)} />;
  return <MainApp />;
}

// ── main App ────────────────────────────────────────────────
function MainApp() {
  const [page, setPage] = useState('dashboard');
  const [records, setRecords] = useLocalRecords();
  const [loading, setLoading] = useState(false);
  const [msg, setMsg] = useState('');
  // 管理者密碼只控制畫面上的匯入／匯出功能；成績資料存在 Google 試算表，能否修改由試算表共用權限控管
  const [isAdmin, setIsAdmin] = useState(() => {
    try { localStorage.removeItem('admin_key'); return localStorage.getItem('fitness_admin') === ADMIN_HASH; } catch { return false; }
  });
  const adminKey = '';

  const [period, setPeriod] = useState(() => {
    // 預設選最新有資料的期別，而非當下日曆期別
    try {
      const recs = readCachedRecords();
      if (recs?.length) {
        const latest = [...new Set(recs.map(r => `${r.year}年${r.semester || '上半年'}`))]
          .sort().reverse()[0];
        if (latest) return latest;
      }
    } catch {}
    return DEFAULT_PERIOD;
  });
  const [brigade, setBrigade] = useState('all');
  const [squad, setSquad] = useState('all');
  const [unit, setUnit] = useState('all');
  const [search, setSearch] = useState('');
  const [recPage, setRecPage] = useState(1);
  const [resPage, setResPage] = useState(1);

  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [showExport, setShowExport] = useState(false);
  const [showImport, setShowImport] = useState(false);
  const [trainingRecordsForExport, setTrainingRecordsForExport] = useState([]);

  // personal analysis state
  const [personalName, setPersonalName] = useState('');
  const [personalResults, setPersonalResults] = useState(null);

  const { year, semester } = parsePeriod(period);

  const filtered = useMemo(() => {
    const kw = search.trim();
    return records.filter(r => {
      if (year && String(r.year) !== String(year)) return false;
      if (semester && String(r.semester || '上半年') !== semester) return false;
      if (brigade !== 'all' && r.brigade !== brigade) return false;
      if (squad !== 'all' && squad !== '') {
        const rSquad = r.squad || getSquadForUnit(r.unit);
        if (rSquad !== squad) return false;
      }
      if (unit !== 'all' && r.unit !== unit) return false;
      if (kw && !String(r.name || '').includes(kw)) return false;
      return true;
    });
  }, [records, year, semester, brigade, squad, unit, search]);

  const stats = useMemo(() => {
    const scored = filtered.map(calcRecord);
    const total = filtered.length;
    const pass = scored.filter(s => s.pass).length;
    const avg = total ? (scored.reduce((s, c) => s + c.total, 0) / total).toFixed(1) : '0.0';
    return { total, pass, avg, rate: total ? ((pass / total) * 100).toFixed(1) : '0.0' };
  }, [filtered]);

  // Cross-year trend data
  const trendData = useMemo(() => {
    const src = brigade !== 'all' ? records.filter(r => r.brigade === brigade) : records;
    const map = {};
    src.forEach(r => {
      const p = `${r.year}年${r.semester || '上半年'}`;
      if (!map[p]) map[p] = [];
      map[p].push(r);
    });
    return Object.entries(map)
      .sort(([a], [b]) => {
        const ya = parseInt(a), yb = parseInt(b);
        const sa = a.includes('上') ? 0 : 1, sb = b.includes('上') ? 0 : 1;
        return ya !== yb ? ya - yb : sa - sb;
      })
      .map(([p, arr]) => {
        const scored = arr.map(calcRecord);
        const pass = scored.filter(s => s.pass).length;
        return {
          period: p, count: arr.length,
          passRate: arr.length ? +(pass / arr.length * 100).toFixed(1) : 0,
          avgScore: arr.length ? +(scored.reduce((s, c) => s + c.total, 0) / arr.length).toFixed(1) : 0,
        };
      });
  }, [records, brigade]);

  // Radar: avg per item for current period
  const radarData = useMemo(() => {
    const items = ['立定跳遠', '後拋擲遠', '折返跑', '菱形槓硬舉', '懸吊', '負重行走', '跑步'];
    const keys = ['standing_jump', 'ball_throw', 'shuttle_run', 'deadlift', 'chin_up', 'loaded_walk', 'run_1500'];
    const values = keys.map(k => {
      if (!filtered.length) return 0;
      return +(filtered.reduce((s, r) => s + (calcRecord(r)[k] || 0), 0) / filtered.length).toFixed(1);
    });
    return { labels: items, values };
  }, [filtered]);

  // Brigade comparison
  const brigadeCompare = useMemo(() => {
    return BRIGADES.map(b => {
      const arr = records.filter(r => r.brigade === b && String(r.year) === year && r.semester === semester);
      const scored = arr.map(calcRecord);
      const pass = scored.filter(s => s.pass).length;
      return {
        brigade: b, count: arr.length,
        passRate: arr.length ? +(pass / arr.length * 100).toFixed(1) : 0,
        avgScore: arr.length ? +(scored.reduce((s, c) => s + c.total, 0) / arr.length).toFixed(1) : 0,
      };
    });
  }, [records, year, semester]);


  // 載入全部資料：成績一律來自 Google 試算表（設定檔 + 本機記住的）；本機匯入但試算表沒有的期別予以保留
  async function loadAllData(current) {
    const sources = [...SHEET_SOURCES, ...getLocalSources()];
    const { records: sheetRecs, errors } = await loadSheetSources(sources);
    if (!sheetRecs.length) throw new Error(errors.join('；') || '沒有設定資料來源');
    // 某個來源讀取失敗時，該期別先沿用上次載入的資料，避免畫面整期消失
    const loaded = new Set(sheetRecs.map(recordPeriodKey));
    const failedKeep = errors.length ? current.filter(r => r.source === 'sheet' && !loaded.has(recordPeriodKey(r))) : [];
    let next = [...sheetRecs, ...failedKeep];
    const covered = new Set(next.map(recordPeriodKey));
    next = [...next, ...current.filter(r => r.source === 'file' && !covered.has(recordPeriodKey(r)))];
    return { records: next, errors };
  }

  function applyLoaded(next) {
    setRecords(next);
    resetPages();
    // 目前期別沒有資料時，自動切到最新有資料的期別
    if (next.length) {
      const latest = [...new Set(next.map(r => `${r.year}年${r.semester || '上半年'}`))].sort().reverse()[0];
      if (latest) setPeriod(p => (next.some(r => `${r.year}年${r.semester || '上半年'}` === p) ? p : latest));
    }
  }

  // 自動載入：全量拉取所有年度，不帶期別篩選（可靠、不受期別選擇影響）
  useEffect(() => {
    setLoading(true);
    loadAllData(records)
      .then(({ records: next, errors }) => {
        applyLoaded(next);
        if (errors.length) showMsg('部分資料載入失敗：' + errors.join('；'));
      })
      .catch(e => showMsg('載入失敗：' + e.message))
      .finally(() => setLoading(false));
  }, []); // eslint-disable-line react-hooks/exhaustive-deps

  function handleDownloadTemplate() {
    const headers = ['號碼', '大隊', '分隊', '姓名', '性別', '年齡', '', '立定跳遠(cm)', '後拋擲遠(m)', '折返跑(趟)', '菱形槓硬舉(kg)', '懸吊屈體(次)', '懸吊屈體(秒)', '負重行走(kg)', '1500跑步(秒)'];
    const example = [1, '第一大隊', '華山分隊', '範例-王小明', '男', 35, '', 220, 8.5, 10, 80, 15, '', 20, 450];
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet([headers, example]);
    XLSX.utils.book_append_sheet(wb, ws, '成績輸入');
    XLSX.writeFile(wb, '常訓體能成績匯入範本.xlsx');
  }

  function resetPages() { setRecPage(1); setResPage(1); }
  function showMsg(text) { setMsg(text); setTimeout(() => setMsg(''), 4000); }

  async function handleAdminLogin() {
    const key = window.prompt('請輸入管理者密碼');
    if (key === null) return;
    if ((await sha256Hex(key.trim())) !== ADMIN_HASH) { window.alert('密碼錯誤，請重新輸入'); return; }
    setIsAdmin(true);
    try { localStorage.setItem('fitness_admin', ADMIN_HASH); } catch {}
    showMsg('管理者模式已啟用');
  }
  function handleAdminLogout() {
    setIsAdmin(false);
    try { localStorage.removeItem('fitness_admin'); } catch {}
    showMsg('已登出');
  }

  // 目前期別對應的 Google 試算表（管理者由此直接編輯成績）
  const periodSheet = SHEET_SOURCES.find(s => s.year === year && s.semester === semester);

  async function handleLoadData() {
    setLoading(true);
    try {
      const { records: next, errors } = await loadAllData(records);
      applyLoaded(next);
      showMsg(`已更新 ${next.length} 筆` + (errors.length ? '（部分失敗：' + errors.join('；') + '）' : ''));
    } catch (e) { showMsg('更新失敗：' + e.message); }
    finally { setLoading(false); }
  }

  function handleImportRecords(incoming, { mode, periods, remembered }) {
    const tagged = incoming.map(r => ({ ...r, source: remembered ? 'sheet' : 'file' }));
    const { records: next, added, updated } = mergeImported(records, tagged, mode);
    setRecords(next);
    resetPages();
    setShowImport(false);
    if (periods.length === 1) setPeriod(periods[0]);
    showMsg(`匯入完成：新增 ${added} 筆、更新 ${updated} 筆` + (isAdmin ? '。要寫回雲端請按「儲存資料」' : ''));
  }

  function handleExportRaw() {
    if (!filtered.length) { showMsg('沒有資料'); return; }
    const h = ['號碼','大隊','中隊','分隊','姓名','性別','年齡','年齡層','立定跳遠(cm)','後拋擲遠(m)','折返跑(趟)','菱形槓硬舉(kg)','懸吊屈體(次)','懸吊屈體(秒)','負重行走(kg)','1500跑步(秒)'];
    const d = filtered.map((r, i) => [i+1, r.brigade, r.squad||getSquadForUnit(r.unit), r.unit, r.name, r.gender, r.age, r.ageGroup, r.standing_jump, r.ball_throw, r.shuttle_run, r.deadlift, r.chin_up_count, r.chin_up_sec, r.loaded_walk, r.run_1500]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([h, ...d]), '原始資料');
    XLSX.writeFile(wb, `常訓體能原始資料_${period}.xlsx`);
  }

  function handleExportResults() {
    if (!filtered.length) { showMsg('沒有資料'); return; }
    const h = ['號碼','大隊','中隊','分隊','姓名','性別','年齡層','立跳','後拋','折返','硬舉','懸吊','負重','跑步','總分','及格'];
    const d = filtered.map((r, i) => { const s = calcRecord(r); return [i+1, r.brigade, r.squad||getSquadForUnit(r.unit), r.unit, r.name, r.gender, r.ageGroup, s.standing_jump, s.ball_throw, s.shuttle_run, s.deadlift, s.chin_up, s.loaded_walk, s.run_1500, s.total, s.pass?'及格':'不及格']; });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([h, ...d]), '換算結果');
    XLSX.writeFile(wb, `常訓體能換算結果_${period}.xlsx`);
  }

  // Personal analysis
  function handlePersonalSearch() {
    const name = personalName.trim();
    if (!name) return;
    const matched = records.filter(r => r.name === name);
    if (!matched.length) { setPersonalResults([]); return; }
    // Group by brigade+unit
    const groups = {};
    matched.forEach(r => {
      const key = `${r.brigade}/${r.unit}`;
      if (!groups[key]) groups[key] = [];
      groups[key].push(r);
    });
    const result = Object.entries(groups).map(([key, recs]) => {
      const sorted = [...recs].sort((a, b) => {
        const ya = parseInt(a.year), yb = parseInt(b.year);
        return ya !== yb ? ya - yb : (a.semester || '').includes('上') ? -1 : 1;
      });
      return { key, recs: sorted };
    });
    setPersonalResults(result);
  }

  const pagedRec = filtered.slice((recPage - 1) * PAGE_SIZE, recPage * PAGE_SIZE);
  const pagedRes = filtered.slice((resPage - 1) * PAGE_SIZE, resPage * PAGE_SIZE);

  const btnStyle = (color = '#dc2626') => ({ border: `1px solid ${color}`, background: color, color: '#fff', borderRadius: 6, padding: '8px 12px', cursor: 'pointer', fontSize: 13 });
  const outlineStyle = (color = '#64748b') => ({ border: `1px solid ${color}`, background: '#fff', color, borderRadius: 6, padding: '6px 12px', cursor: 'pointer', fontSize: 13 });

  return (
    <div className="app">
      <aside className={sidebarOpen ? "sidebar open" : "sidebar"}>
        <div className="logo"><b>臺北消防局</b><span>常訓體能成績管理系統</span><small style={{display:"block",fontSize:11,color:"#94a3b8",marginTop:4,lineHeight:1.4}}>統整各單位常訓體能成績，支援跨年度查詢與報表輸出。</small></div>
        {pages.map(p => (
          <button key={p.id} className={page === p.id ? 'active' : ''} onClick={() => { setPage(p.id); setSidebarOpen(false); }}>
            <i className={p.icon}></i>{p.label}
          </button>
        ))}
        <small style={{ marginTop: 'auto' }}>{isAdmin ? '管理者模式' : '查詢模式'}</small>
      </aside>
      <div className={sidebarOpen ? 'sidebar-backdrop open' : 'sidebar-backdrop'} onClick={() => setSidebarOpen(false)} />

      <main className="main">
        <header>
          <button className="hamburger" onClick={() => setSidebarOpen(o => !o)}><i className="ri-menu-line" /></button>
          <h1>{pages.find(p => p.id === page)?.label}</h1>
          <div style={{ display: 'flex', gap: 8, alignItems: 'center' }}>
            {msg && <span style={{ fontSize: 13, color: 'var(--muted)' }}>{msg}</span>}
            <button onClick={() => setShowExport(true)} style={{ ...outlineStyle('#059669'), display:'flex', alignItems:'center', gap:4 }}>
              <i className="ri-download-2-line"></i>匯出
            </button>
            {isAdmin
              ? <button onClick={handleAdminLogout} style={outlineStyle('#dc2626')}>登出管理者</button>
              : <button onClick={handleAdminLogin} style={outlineStyle()}>管理者登入</button>}
            {gatewayEnabled() && (
              <button onClick={() => { logout(); location.reload(); }} style={{ ...outlineStyle(), display:'flex', alignItems:'center', gap:4 }} title="登出並清除本頁暫存成績">
                <i className="ri-logout-box-r-line"></i>登出
              </button>
            )}
          </div>
        </header>

        {/* Top loading progress bar */}
        <div className={loading ? 'progress-bar active' : 'progress-bar'} />

        {/* Shared toolbar */}
        {['dashboard', 'records', 'results'].includes(page) && (
          <section style={{ paddingBottom: 0 }}>
            <div className="toolbar">
              <button style={btnStyle('#475569')} onClick={handleLoadData} disabled={loading}>
                {loading ? '更新中...' : '更新資料'}
              </button>
              {isAdmin && <>
                {periodSheet && (
                  <a href={periodSheet.url} target="_blank" rel="noopener noreferrer" style={{ ...btnStyle('#2563eb'), textDecoration: 'none' }}>
                    編輯{period}試算表
                  </a>
                )}
                <button style={btnStyle('#059669')} onClick={handleExportRaw}>匯出原始資料</button>
                <button style={btnStyle('#059669')} onClick={handleExportResults}>匯出換算結果</button>
                <button style={btnStyle('#059669')} onClick={() => setShowImport(true)}>匯入成績</button>
                <button style={outlineStyle('#059669')} onClick={handleDownloadTemplate}>下載範本</button>
              </>}
            </div>
          </section>
        )}

        {/* Dashboard */}
        {page === 'dashboard' && (
          <DashboardPage
            brigade={brigade}
            setBrigade={setBrigade}
            trendData={trendData}
            trainingRecords={trainingRecordsForExport}
            records={records}
          />
        )}

        {/* Records */}
        {page === 'records' && (
          <RecordsPage
            isAdmin={isAdmin}
            period={period}
            setPeriod={setPeriod}
            brigade={brigade}
            setBrigade={setBrigade}
            squad={squad}
            setSquad={setSquad}
            unit={unit}
            setUnit={setUnit}
            search={search}
            setSearch={setSearch}
            resetPages={resetPages}
            pagedRec={pagedRec}
            filtered={filtered}
            recPage={recPage}
            setRecPage={setRecPage}
          />
        )}

        {/* Results */}
        {page === 'results' && (
          <ResultsPage
            period={period}
            setPeriod={setPeriod}
            brigade={brigade}
            setBrigade={setBrigade}
            squad={squad}
            setSquad={setSquad}
            resetPages={resetPages}
            pagedRes={pagedRes}
            filtered={filtered}
            resPage={resPage}
            setResPage={setResPage}
          />
        )}

        {/* Analysis */}
        {page === 'analysis' && (
          <AnalysisPage
            brigade={brigade}
            setBrigade={setBrigade}
            trendData={trendData}
            brigadeCompare={brigadeCompare}
            period={period}
            records={records}
            personalName={personalName}
            setPersonalName={setPersonalName}
            personalResults={personalResults}
            handlePersonalSearch={handlePersonalSearch}
            btnStyle={btnStyle}
          />
        )}
        {/* Training Records */}
        {page === 'training' && (
          <TrainingPage isAdmin={isAdmin} adminKey={adminKey} onRecordsChange={setTrainingRecordsForExport} onLoadingChange={setLoading} />
        )}

      </main>

      {showExport && (
        <ExportModal
          fitnessRecords={records}
          trainingRecords={trainingRecordsForExport}
          period={period}
          onClose={() => setShowExport(false)}
        />
      )}

      {showImport && (
        <ImportModal
          defaultPeriod={period}
          onImport={handleImportRecords}
          onDownloadTemplate={handleDownloadTemplate}
          onClose={() => setShowImport(false)}
        />
      )}

    </div>
  );
}
