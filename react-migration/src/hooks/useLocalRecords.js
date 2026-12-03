import { useCallback, useState } from 'react';
import { gatewayEnabled } from '../lib/gateway.js';

// 有通關密碼保護時，成績只放在記憶體，不寫入本機任何儲存空間；重新整理或關閉分頁即消失
const persist = !gatewayEnabled();
if (!persist) { try { localStorage.removeItem('fitness_records'); } catch {} }

export function readCachedRecords() {
  if (!persist) return [];
  try { return JSON.parse(localStorage.getItem('fitness_records') || '[]'); } catch { return []; }
}

export function useLocalRecords() {
  const [records, setRecords] = useState(readCachedRecords);
  const replace = useCallback(next => {
    setRecords(next);
    if (persist) { try { localStorage.setItem('fitness_records', JSON.stringify(next)); } catch {} }
  }, []);
  return [records, replace];
}
