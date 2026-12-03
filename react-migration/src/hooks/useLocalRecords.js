import { useCallback, useState } from 'react';
import { gatewayEnabled } from '../lib/gateway.js';

// 有通關密碼保護時，成績只暫存在本分頁（sessionStorage），關閉即清除，不留在裝置上
const store = () => (gatewayEnabled() ? sessionStorage : localStorage);
if (gatewayEnabled()) { try { localStorage.removeItem('fitness_records'); } catch {} }

export function readCachedRecords() {
  try { return JSON.parse(store().getItem('fitness_records') || '[]'); } catch { return []; }
}

export function useLocalRecords() {
  const [records, setRecords] = useState(readCachedRecords);
  const replace = useCallback(next => {
    setRecords(next);
    try { store().setItem('fitness_records', JSON.stringify(next)); } catch {}
  }, []);
  return [records, replace];
}
