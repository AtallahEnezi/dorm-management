'use client';

import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import { createTranslator, type Lang } from '@/lib/i18n';
import {
  FLOORS,
  MAX_BEDS,
  TOTAL_ROOMS,
  getFloor,
  type Resident,
  type Room,
  type RoomsMap,
} from '@/lib/types';

interface Props {
  initialRooms: RoomsMap;
  initialAdmin: boolean;
  initialSynced: boolean;
}

type FilterKind = 'all' | 'm' | 'f' | 'e';
type ViewKind = 'rooms' | 'dir';

interface ImportEntry {
  room: number;
  n: string;
  id: string;
  st: string;
  ph: string;
  beds: number;
}

interface ImportState {
  fileName: string;
  sheetNames: string[];
  activeSheet: string;
  cols: string[];
  data: string[][];
  map: Record<string, number>;
}

const STORAGE_KEY = 'dorm-rooms-v1';

const FLD: [string, string, string[]][] = [
  ['room', 'الغرفة', ['الغرفة', 'غرفة', 'رقم الغرفة', 'room', 'room no', 'room number']],
  ['n', 'الاسم', ['الاسم', 'اسم', 'اسم العامل', 'الاسم الكامل', 'name', 'full name', 'employee', 'worker']],
  ['id', 'ID', ['id', 'id number', 'الهوية', 'رقم الهوية', 'هوية', 'الرقم الوطني', 'iqama', 'national id']],
  ['st', 'Staff', ['staff', 'الموظف', 'رقم الموظف', 'staff id', 'emp id', 'employee id']],
  ['ph', 'الهاتف', ['الهاتف', 'هاتف', 'رقم الهاتف', 'الجوال', 'موبايل', 'رقم الجوال', 'phone', 'mobile', 'tel']],
  ['beds', 'الأسرّة (اختياري)', ['الأسرة', 'أسرة', 'عدد الأسرة', 'beds', 'bed']],
];

const digitsOnly = (s?: string) => (s || '').replace(/[^\d+]/g, '');

const whatsappUrl = (s?: string) => {
  let d = digitsOnly(s);
  if (d.startsWith('+')) d = d.slice(1);
  else if (d.startsWith('00')) d = d.slice(2);
  else if (d.startsWith('05')) d = '966' + d.slice(1);
  else if (d.startsWith('07')) d = '962' + d.slice(1);
  return 'https://wa.me/' + d;
};

const normVal = (k: 'id' | 'ph', s?: string) => (k === 'ph' ? digitsOnly(s) : (s || '').trim().toLowerCase());

const arabicToLatinDigits = (s: string) =>
  String(s).replace(/[٠-٩]/g, (d) => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)));

const normHeader = (s: unknown) =>
  String(s ?? '')
    .toLowerCase()
    .replace(/[\u064B-\u0652\u0640]/g, '')
    .replace(/[أإآ]/g, 'ا')
    .replace(/ة/g, 'ه')
    .replace(/ى/g, 'ي')
    .replace(/[\s_.\-]/g, '');

function detectColumns(cols: string[]): Record<string, number> {
  const m: Record<string, number> = {};
  const used = new Set<number>();
  const normalized = cols.map(normHeader);

  [0, 1].forEach((pass) => {
    FLD.forEach(([k, , syn]) => {
      if (m[k] >= 0) return;
      const synNorm = syn.map(normHeader);
      const idx = normalized.findIndex(
        (c, j) =>
          !used.has(j) &&
          (pass ? c.length > 2 && synNorm.some((x) => x.length > 2 && c.includes(x)) : synNorm.includes(c))
      );
      m[k] = idx;
      if (idx >= 0) used.add(idx);
    });
  });

  return m;
}

function scoreRows(rows: string[][]) {
  let best = { sc: -1, hi: 0 };
  for (let i = 0; i < Math.min(15, rows.length - 1); i++) {
    const m = detectColumns(rows[i].map((c) => String(c).trim()));
    const sc = (m.room >= 0 ? 3 : 0) + (m.n >= 0 ? 1 : 0) + (m.ph >= 0 ? 1 : 0) + (m.st >= 0 || m.id >= 0 ? 1 : 0);
    if (sc > best.sc) best = { sc, hi: i };
  }
  return best;
}

function avatarColors(name?: string) {
  let s = 0;
  for (const ch of name || '?') s += ch.charCodeAt(0);
  const u = (s * 47) % 360;
  return {
    background: `hsl(${u} 70% 82%)`,
    color: `hsl(${u} 50% 22%)`,
  };
}

function initialChar(p: { n?: string }) {
  return (p.n || '').trim().charAt(0) || '؟';
}

function roomStatus(r: Room): 'e' | 'm' | 'f' {
  if (!r.res.length) return 'e';
  return r.res.length < r.beds ? 'm' : 'f';
}

function isMissingData(p: Resident) {
  return !digitsOnly(p.ph) || !(p.id || '').trim();
}

function sameResident(p: Resident, e: ImportEntry) {
  return (
    (p.id && e.id && normVal('id', p.id) === normVal('id', e.id)) ||
    (p.ph && e.ph && digitsOnly(p.ph) === digitsOnly(e.ph)) ||
    (p.n && e.n && p.n.trim() === e.n.trim())
  );
}

function downloadBlob(filename: string, data: ArrayBuffer | Uint8Array | string, mime: string) {
  const blob =
    typeof data === 'string'
      ? new Blob([data], { type: mime })
      : new Blob([data instanceof Uint8Array ? new Uint8Array(data) : data], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function buildWorkbookBuffer(
  sheets: [string, (string | number)[][], number[]][],
  isRtl: boolean
): Uint8Array {
  const wb = XLSX.utils.book_new();
  sheets.forEach(([name, rows, widths]) => {
    const ws = XLSX.utils.aoa_to_sheet(rows);
    ws['!cols'] = widths.map((wch) => ({ wch }));
    XLSX.utils.book_append_sheet(wb, ws, name);
  });
  wb.Workbook = { Views: [{ RTL: isRtl }] };
  return XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as Uint8Array;
}

function boomConfetti() {
  if (typeof window === 'undefined' || !document.body.animate) return;
  if (window.matchMedia('(prefers-reduced-motion: reduce)').matches) return;
  const emojis = ['🎉', '✨', '🎊', '⭐', '💛'];
  for (let i = 0; i < 22; i++) {
    const s = document.createElement('span');
    s.textContent = emojis[i % 5];
    s.style.cssText = `position:fixed;left:50%;top:55%;font-size:${14 + Math.random() * 14}px;z-index:40;pointer-events:none`;
    document.body.append(s);
    const a = Math.random() * Math.PI * 2;
    const d = 120 + Math.random() * 220;
    s.animate(
      [
        { transform: 'translate(-50%,-50%) scale(.4)', opacity: 1 },
        {
          transform: `translate(calc(-50% + ${Math.cos(a) * d}px),calc(-50% + ${Math.sin(a) * d + 160}px)) rotate(${Math.random() * 540 - 270}deg)`,
          opacity: 0,
        },
      ],
      { duration: 1100 + Math.random() * 700, easing: 'cubic-bezier(.2,.7,.3,1)' }
    ).onfinish = () => s.remove();
  }
}

export default function DormApp({ initialRooms, initialAdmin, initialSynced }: Props) {
  const [rooms, setRooms] = useState<RoomsMap>(initialRooms);
  const [adm, setAdm] = useState<boolean>(initialAdmin);
  const [synced, setSynced] = useState<boolean>(initialSynced);
  const [saving, setSaving] = useState<boolean>(false);
  const [lang, setLang] = useState<Lang>('ar');
  const [themeMode, setThemeMode] = useState<'light' | 'dark'>('light');
  const [isNight, setIsNight] = useState<boolean>(false);
  const [hour, setHour] = useState<number>(12);

  const [query, setQuery] = useState<string>('');
  const [flt, setFlt] = useState<FilterKind>('all');
  const [view, setView] = useState<ViewKind>('rooms');
  const [onlyMiss, setOnlyMiss] = useState<boolean>(false);

  // Room editor modal
  const [editingRoomNum, setEditingRoomNum] = useState<number | null>(null);
  const [draft, setDraft] = useState<Room | null>(null);

  // Admin login modal
  const [loginOpen, setLoginOpen] = useState<boolean>(false);
  const [loginPassword, setLoginPassword] = useState<string>('');
  const [loginError, setLoginError] = useState<string>('');
  const [loginBusy, setLoginBusy] = useState<boolean>(false);

  // Import modal
  const [impOpen, setImpOpen] = useState<boolean>(false);
  const [impState, setImpState] = useState<ImportState | null>(null);
  const [impMode, setImpMode] = useState<'add' | 'rep'>('add');
  const [impGrow, setImpGrow] = useState<boolean>(true);
  const [undoSnapshot, setUndoSnapshot] = useState<RoomsMap | null>(null);
  const workbookRef = useRef<XLSX.WorkBook | null>(null);
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const searchInputRef = useRef<HTMLInputElement | null>(null);

  // Toast
  const [toastMsg, setToastMsg] = useState<string>('');
  const toastTimer = useRef<ReturnType<typeof setTimeout> | null>(null);
  const lastLoadRef = useRef<number>(Date.now());

  const TX = useMemo(() => createTranslator(lang), [lang]);

  const showToast = useCallback((msg: string) => {
    setToastMsg(msg);
    if (toastTimer.current) clearTimeout(toastTimer.current);
    toastTimer.current = setTimeout(() => setToastMsg(''), 3200);
  }, []);

  const getRoom = useCallback(
    (n: number): Room => rooms[n] || { n, beds: 0, res: [], upd: 0 },
    [rooms]
  );

  // Initialize theme, language, and time-of-day on client mount
  useEffect(() => {
    const h = new Date().getHours();
    setHour(h);
    setIsNight(h >= 19 || h < 5);

    try {
      const savedTheme = localStorage.getItem('dorm-theme');
      const t = savedTheme === 'dark' ? 'dark' : 'light';
      setThemeMode(t);
      document.documentElement.dataset.theme = t;
    } catch {
      // ignore storage errors
    }

    try {
      const savedLang = localStorage.getItem('dorm-lang');
      if (savedLang === 'en') setLang('en');
    } catch {
      // ignore storage errors
    }
  }, []);

  // Sync document direction, language, and title
  useEffect(() => {
    document.documentElement.lang = lang;
    document.documentElement.dir = lang === 'en' ? 'ltr' : 'rtl';
    document.title = TX('إدارة غرف السكن');
  }, [lang, TX]);

  // Cache rooms locally
  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(rooms));
    } catch {
      // ignore
    }
  }, [rooms]);

  const loadFromServer = useCallback(async () => {
    try {
      lastLoadRef.current = Date.now();
      const res = await fetch('/api/rooms', { cache: 'no-store' });
      if (!res.ok) return;
      const data = (await res.json()) as { ok?: boolean; admin?: boolean; rooms?: RoomsMap };
      if (!data.ok) return;
      setAdm(Boolean(data.admin));
      if (data.rooms) setRooms(data.rooms);
      setSynced(true);
    } catch {
      // keep current state
    }
  }, []);

  const saveRoomsBatch = useCallback(
    async (changedRooms: Room[]): Promise<boolean> => {
      if (!adm || !changedRooms.length) return false;
      setSaving(true);
      try {
        const res = await fetch('/api/rooms', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ rooms: changedRooms }),
        });
        const data = (await res.json()) as { ok?: boolean; err?: string };
        if (res.ok && data.ok) {
          setSynced(true);
          return true;
        }
        if (res.status === 401 || data.err === 'auth') {
          setAdm(false);
          setEditingRoomNum(null);
          setDraft(null);
          setImpOpen(false);
          showToast(TX('انتهت الجلسة، سجّل دخول من جديد'));
          await loadFromServer();
          return false;
        }
        showToast(TX('تعذر الحفظ على السيرفر'));
        await loadFromServer();
        return false;
      } catch {
        showToast(TX('تعذر الحفظ على السيرفر'));
        return false;
      } finally {
        setSaving(false);
      }
    },
    [adm, TX, showToast, loadFromServer]
  );

  // Auto-refresh every 2 minutes & on visibility change for non-admin viewers
  useEffect(() => {
    const interval = setInterval(() => {
      if (!adm && document.visibilityState === 'visible') {
        void loadFromServer();
      }
    }, 120_000);

    const onVis = () => {
      if (!adm && document.visibilityState === 'visible' && Date.now() - lastLoadRef.current > 30_000) {
        void loadFromServer();
      }
    };
    document.addEventListener('visibilitychange', onVis);
    return () => {
      clearInterval(interval);
      document.removeEventListener('visibilitychange', onVis);
    };
  }, [adm, loadFromServer]);

  // Global keyboard shortcuts (Esc to close modals, / to focus search)
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setEditingRoomNum(null);
        setDraft(null);
        setImpOpen(false);
        setLoginOpen(false);
      }
      if (
        e.key === '/' &&
        document.activeElement &&
        !/INPUT|TEXTAREA|SELECT/.test(document.activeElement.tagName)
      ) {
        e.preventDefault();
        searchInputRef.current?.focus();
      }
    };
    document.addEventListener('keydown', onKeyDown);
    return () => document.removeEventListener('keydown', onKeyDown);
  }, []);

  // Drag-and-drop Excel import anywhere on page for admins
  const readImportFile = useCallback(
    async (file: File) => {
      try {
        const buf = await file.arrayBuffer();
        const wb = XLSX.read(buf, { type: 'array', codepage: 65001 });
        workbookRef.current = wb;

        const sheetRows = (name: string) =>
          (XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: '', raw: false }) as string[][]).filter(
            (r) => r.some((c) => String(c).trim())
          );

        let bestSheet = wb.SheetNames[0];
        let bestScore = -1;
        wb.SheetNames.forEach((n) => {
          const a = sheetRows(n);
          if (a.length < 2) return;
          const sc = scoreRows(a).sc;
          if (sc > bestScore) {
            bestScore = sc;
            bestSheet = n;
          }
        });

        const a = sheetRows(bestSheet);
        if (a.length < 2) {
          showToast(TX('الملف فاضي أو فيه صف واحد بس'));
          return;
        }
        const hi = scoreRows(a).hi;
        const cols = a[hi].map((c, i) => String(c).trim() || TX('عمود ') + (i + 1));
        setImpState({
          fileName: file.name,
          sheetNames: wb.SheetNames,
          activeSheet: bestSheet,
          cols,
          data: a.slice(hi + 1),
          map: detectColumns(cols),
        });
      } catch (err) {
        const msg = err instanceof Error ? err.message : String(err);
        showToast(`${TX('ما قدرت أقرأ الملف، تأكد إنه Excel أو CSV')} (${msg})`);
      }
    },
    [TX, showToast]
  );

  useEffect(() => {
    const onDragOver = (e: DragEvent) => e.preventDefault();
    const onDrop = (e: DragEvent) => {
      e.preventDefault();
      const f = e.dataTransfer?.files?.[0];
      if (f && adm) {
        setImpOpen(true);
        setImpState(null);
        void readImportFile(f);
      }
    };
    window.addEventListener('dragover', onDragOver);
    window.addEventListener('drop', onDrop);
    return () => {
      window.removeEventListener('dragover', onDragOver);
      window.removeEventListener('drop', onDrop);
    };
  }, [adm, readImportFile]);

  const toggleTheme = () => {
    const next = themeMode === 'dark' ? 'light' : 'dark';
    setThemeMode(next);
    document.documentElement.dataset.theme = next;
    try {
      localStorage.setItem('dorm-theme', next);
    } catch {
      // ignore
    }
  };

  const toggleLang = () => {
    const next: Lang = lang === 'en' ? 'ar' : 'en';
    setLang(next);
    try {
      localStorage.setItem('dorm-lang', next);
    } catch {
      // ignore
    }
  };

  // Summary statistics
  const stats = useMemo(() => {
    let tb = 0;
    let to = 0;
    let fr = 0;
    let occ = 0;
    let missingCount = 0;
    const cnt: Record<FilterKind, number> = { all: TOTAL_ROOMS, m: 0, f: 0, e: 0 };

    for (let n = 1; n <= TOTAL_ROOMS; n++) {
      const r = getRoom(n);
      const o = r.res.length;
      const s = roomStatus(r);
      tb += r.beds;
      to += o;
      fr += Math.max(0, r.beds - o);
      cnt[s]++;
      if (o) occ++;
      r.res.forEach((p) => {
        if (isMissingData(p)) missingCount++;
      });
    }
    const pct = tb ? Math.round(Math.min(100, (to / tb) * 100)) : 0;
    return { tb, to, fr, occ, cnt, pct, missingCount };
  }, [getRoom]);

  // Search results
  const searchResults = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return null;
    const out: [number, Resident][] = [];
    for (let n = 1; n <= TOTAL_ROOMS; n++) {
      getRoom(n).res.forEach((p) => {
        if (String(n) === q || [p.n, p.id || '', p.st, p.ph].join(' ').toLowerCase().includes(q)) {
          out.push([n, p]);
        }
      });
    }
    return out;
  }, [query, getRoom]);

  // Directory entries
  const directoryGroups = useMemo(() => {
    let all: [number, Resident][] = [];
    for (let n = 1; n <= TOTAL_ROOMS; n++) {
      getRoom(n).res.forEach((p) => all.push([n, p]));
    }
    if (onlyMiss) {
      all = all.filter(([, p]) => isMissingData(p));
    }
    all.sort((a, b) => (a[1].n || '').localeCompare(b[1].n || '', lang === 'en' ? 'en' : 'ar'));

    const groups: { letter: string; items: [number, Resident][] }[] = [];
    for (const item of all) {
      const letter = initialChar(item[1]).replace(/[أإآ]/, 'ا');
      const last = groups[groups.length - 1];
      if (!last || last.letter !== letter) {
        groups.push({ letter, items: [item] });
      } else {
        last.items.push(item);
      }
    }
    return groups;
  }, [getRoom, onlyMiss, lang]);

  // Helper labels
  const roomTag = (r: Room) => {
    const s = roomStatus(r);
    if (s === 'e') return TX('فارغة');
    if (s === 'm') return TX('متاح ') + (r.beds - r.res.length);
    return r.res.length > r.beds ? TX('زيادة ') + (r.res.length - r.beds) : TX('ممتلئة');
  };

  const agoText = (t: number) => {
    const m = Math.round((Date.now() - t) / 60_000);
    if (m < 1) return TX('هلأ');
    if (m < 60) return TX('قبل ') + m + TX(' دقيقة');
    if (m < 1440) return TX('قبل ') + Math.round(m / 60) + TX(' ساعة');
    return TX('قبل ') + Math.round(m / 1440) + TX(' يوم');
  };

  const findDuplicateWarning = (p: Resident, k: 'id' | 'ph', idxInDraft: number) => {
    const v = normVal(k, p[k]);
    if (v.length < 4) return '';
    for (let n = 1; n <= TOTAL_ROOMS; n++) {
      const list = n === editingRoomNum && draft ? draft.res : getRoom(n).res;
      for (let j = 0; j < list.length; j++) {
        if (n === editingRoomNum && j === idxInDraft) continue;
        const q = list[j];
        if (normVal(k, q[k]) === v) {
          return (
            TX('تنبيه: ') +
            (k === 'ph' ? TX('نفس الرقم') : TX('نفس الـ ID')) +
            TX(' عند ') +
            (q.n || TX('ساكن')) +
            TX(' (غرفة ') +
            n +
            ')'
          );
        }
      }
    }
    return '';
  };

  // Room modal actions
  const openRoom = (n: number) => {
    setEditingRoomNum(n);
    setDraft(JSON.parse(JSON.stringify(getRoom(n))) as Room);
  };

  const closeRoom = () => {
    setEditingRoomNum(null);
    setDraft(null);
  };

  const handleSaveRoom = async () => {
    if (!adm || !draft || editingRoomNum === null) return;
    const cleanedRes = draft.res.filter((p) => p.n || p.id || p.st || p.ph);
    const updated: Room = { ...draft, res: cleanedRes, upd: Date.now() };
    const wasStatus = roomStatus(getRoom(editingRoomNum));

    setRooms((prev) => ({ ...prev, [updated.n]: updated }));
    closeRoom();
    if (roomStatus(updated) === 'f' && wasStatus !== 'f' && updated.res.length <= updated.beds) {
      boomConfetti();
    }

    const ok = await saveRoomsBatch([updated]);
    if (ok) showToast(TX('تم حفظ الغرفة ✓'));
  };

  const handleMoveResident = async (resIndex: number, targetRoomNum: number) => {
    if (!adm || !draft) return;
    const nextDraftRes = [...draft.res];
    const [moved] = nextDraftRes.splice(resIndex, 1);
    if (!moved) return;

    const now = Date.now();
    const updatedSource: Room = {
      ...draft,
      res: nextDraftRes.filter((x) => x.n || x.id || x.st || x.ph),
      upd: now,
    };
    const targetRoom = JSON.parse(JSON.stringify(getRoom(targetRoomNum))) as Room;
    targetRoom.res.push(moved);
    targetRoom.upd = now;

    setRooms((prev) => ({
      ...prev,
      [updatedSource.n]: updatedSource,
      [targetRoom.n]: targetRoom,
    }));
    closeRoom();

    const ok = await saveRoomsBatch([updatedSource, targetRoom]);
    if (ok) {
      showToast(`${TX('تم نقل ')}${moved.n || TX('الساكن')}${TX(' إلى غرفة ')}${targetRoomNum} ✓`);
    }
  };

  // Admin login/logout
  const handleAdminButton = async () => {
    if (adm) {
      try {
        await fetch('/api/auth/logout', { method: 'POST' });
      } catch {
        // ignore
      }
      setAdm(false);
      closeRoom();
      setImpOpen(false);
      await loadFromServer();
      showToast(TX('تم الخروج'));
      return;
    }
    setLoginPassword('');
    setLoginError('');
    setLoginOpen(true);
  };

  const handleLoginSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (loginBusy) return;
    setLoginBusy(true);
    setLoginError('');
    try {
      const res = await fetch('/api/auth/login', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ password: loginPassword }),
      });
      const data = (await res.json()) as { ok?: boolean; err?: string };
      if (!res.ok || !data.ok) {
        if (data.err === 'locked') setLoginError(TX('محاولات كثيرة، جرّب بعد شوي'));
        else if (data.err === 'nopass') setLoginError(TX('لم تُضبط كلمة المرور في إعدادات السيرفر'));
        else setLoginError(TX('كلمة المرور غلط'));
        return;
      }
      setLoginOpen(false);
      setAdm(true);
      await loadFromServer();
      showToast(TX('تم الدخول ✓ صرت تقدر تعدّل'));
    } catch {
      setLoginError(TX('تعذر الاتصال بالسيرفر'));
    } finally {
      setLoginBusy(false);
    }
  };

  // Excel export & template download
  const handleExport = () => {
    try {
      const dateStr = new Date().toISOString().slice(0, 10);
      const residentsSheet: (string | number)[][] = [
        [TX('الغرفة'), TX('الطابق'), TX('الاسم'), 'ID', 'Staff', TX('الهاتف')],
      ];
      const roomsSheet: (string | number)[][] = [
        [TX('الغرفة'), TX('الطابق'), TX('الأسرّة'), TX('السكان'), TX('المتاح'), TX('الحالة')],
      ];
      for (let n = 1; n <= TOTAL_ROOMS; n++) {
        const r = getRoom(n);
        r.res.forEach((p) => {
          residentsSheet.push([n, getFloor(n), p.n || '', p.id || '', p.st || '', p.ph || '']);
        });
        roomsSheet.push([
          n,
          getFloor(n),
          r.beds,
          r.res.length,
          Math.max(0, r.beds - r.res.length),
          roomTag(r),
        ]);
      }
      const data = buildWorkbookBuffer(
        [
          [TX('السكان'), residentsSheet, [8, 8, 24, 16, 12, 16]],
          [TX('الغرف'), roomsSheet, [8, 8, 10, 10, 10, 12]],
        ],
        lang !== 'en'
      );
      downloadBlob(
        `residents-${dateStr}.xlsx`,
        data,
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
      showToast(TX('تم تجهيز الملف ✓'));
    } catch {
      showToast(TX('تعذر التصدير هون، جرّب من المتصفح'));
    }
  };

  const handleDownloadTemplate = () => {
    const data = buildWorkbookBuffer(
      [
        [
          TX('السكان'),
          [
            [TX('الغرفة'), TX('الاسم'), 'ID', 'Staff', TX('الهاتف')],
            [1, TX('أحمد خالد'), '9801234567', 'S-101', '0591234567'],
            [1, TX('سامر علي'), '', 'S-102', '0577000111'],
          ],
          [8, 22, 14, 10, 14],
        ],
      ],
      lang !== 'en'
    );
    downloadBlob(
      'residents-template.xlsx',
      data,
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    showToast(TX('تم تجهيز الملف ✓'));
  };

  // Import sheet switching & preview computation
  const handleSelectSheet = (sheetName: string) => {
    const wb = workbookRef.current;
    if (!wb || !impState) return;
    const a = (
      XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: '', raw: false }) as string[][]
    ).filter((r) => r.some((c) => String(c).trim()));
    if (a.length < 2) {
      showToast(TX('الملف فاضي أو فيه صف واحد بس'));
      return;
    }
    const hi = scoreRows(a).hi;
    const cols = a[hi].map((c, i) => String(c).trim() || TX('عمود ') + (i + 1));
    setImpState({
      ...impState,
      activeSheet: sheetName,
      cols,
      data: a.slice(hi + 1),
      map: detectColumns(cols),
    });
  };

  const impPreview = useMemo(() => {
    if (!impState) return null;
    const m = impState.map;
    const g = (r: string[], k: string) => (m[k] >= 0 ? String(r[m[k]] ?? '').trim() : '');
    const ok: ImportEntry[] = [];
    const bad: string[] = [];
    const bo: ImportEntry[] = [];
    const junk = /^(#n\/a|#value!|em|vacant|-)$/i;
    let lastRoom = 0;

    impState.data.forEach((r, i) => {
      let room = parseInt(arabicToLatinDigits(g(r, 'room')).replace(/\D/g, ''), 10);
      if (room >= 1) lastRoom = room;
      else if (m.room >= 0 && lastRoom >= 1) room = lastRoom;

      let ph = digitsOnly(arabicToLatinDigits(g(r, 'ph')));
      if (/^[75]\d{8}$/.test(ph)) ph = '0' + ph;

      let n = g(r, 'n');
      let id = arabicToLatinDigits(g(r, 'id'));
      let st = g(r, 'st');
      if (junk.test(n)) n = '';
      if (junk.test(st)) st = '';
      if (junk.test(id)) id = '';
      if (!id && /^\d{9,}$/.test(st)) {
        id = st;
        st = '';
      }

      const beds = parseInt(arabicToLatinDigits(g(r, 'beds')), 10) || 0;
      const entry: ImportEntry = { room, n, id, st, ph, beds };
      if (!entry.n && !entry.id && !entry.ph && !entry.st) {
        if (entry.beds && room >= 1 && room <= TOTAL_ROOMS) bo.push(entry);
        return;
      }
      if (room >= 1 && room <= TOTAL_ROOMS) {
        ok.push(entry);
      } else {
        bad.push(`${TX('صف ')}${i + 2}${TX(': رقم الغرفة غير صالح (')}${g(r, 'room') || TX('فارغ')})`);
      }
    });

    let dupCount = 0;
    const seen = new Set<string>();
    ok.forEach((e) => {
      const key = e.ph || e.id;
      if (key) {
        if (seen.has(key)) dupCount++;
        seen.add(key);
      }
    });

    return { ok, bad, bo, dupCount, roomCount: new Set(ok.map((e) => e.room)).size };
  }, [impState, TX]);

  const handleApplyImport = async () => {
    if (!adm || !impPreview) return;
    const prevSnapshot = JSON.parse(JSON.stringify(rooms)) as RoomsMap;
    const next = JSON.parse(JSON.stringify(rooms)) as RoomsMap;

    if (impMode === 'rep') {
      for (const k of Object.keys(next)) {
        next[Number(k)].res = [];
      }
    }

    impPreview.ok.forEach((e) => {
      const r = next[e.room] || (next[e.room] = { n: e.room, beds: 0, res: [], upd: 0 });
      if (!r.res.some((p) => sameResident(p, e))) {
        r.res.push({ n: e.n, id: e.id, st: e.st, ph: e.ph });
      }
      if (e.beds) r.beds = Math.max(r.beds, e.beds);
    });

    impPreview.bo.forEach((e) => {
      const r = next[e.room] || (next[e.room] = { n: e.room, beds: 0, res: [], upd: 0 });
      r.beds = Math.max(r.beds, e.beds);
    });

    const changed: Room[] = [];
    const now = Date.now();
    for (let n = 1; n <= TOTAL_ROOMS; n++) {
      const r = next[n];
      if (!r) continue;
      if (impGrow) r.beds = Math.max(r.beds, r.res.length);
      if (JSON.stringify(r) !== JSON.stringify(rooms[n] || null)) {
        r.upd = now;
        changed.push(r);
      }
    }

    setRooms(next);
    setUndoSnapshot(prevSnapshot);
    setImpOpen(false);
    setImpState(null);

    if (changed.length) {
      const ok = await saveRoomsBatch(changed);
      if (ok) {
        showToast(
          `${TX('تم استيراد ')}${impPreview.ok.length}${TX(' ساكن ✓ (')}${changed.length}${TX(' غرفة تحدّثت)')}`
        );
      }
    }
  };

  const handleUndoImport = async () => {
    if (!adm || !undoSnapshot) return;
    const changed: Room[] = [];
    const now = Date.now();
    for (let n = 1; n <= TOTAL_ROOMS; n++) {
      const target = undoSnapshot[n] || { n, beds: 0, res: [], upd: now };
      if (JSON.stringify(target) !== JSON.stringify(rooms[n] || null)) {
        changed.push({ ...target, upd: now });
      }
    }
    setRooms(undoSnapshot);
    setUndoSnapshot(null);
    if (changed.length) {
      const ok = await saveRoomsBatch(changed);
      if (ok) showToast(TX('تم التراجع عن الاستيراد ↩️'));
    }
  };

  const renderAvatars = (r: Room, max: number) => {
    const o = r.res.length;
    const t = Math.max(r.beds, o);
    const items: React.ReactNode[] = [];
    for (let i = 0; i < Math.min(t, max); i++) {
      if (i < o) {
        const p = r.res[i];
        items.push(
          <div key={i} className={`pa${i >= r.beds ? ' x' : ''}`} style={avatarColors(p.n)}>
            {initialChar(p)}
          </div>
        );
      } else {
        items.push(
          <div key={i} className="pa free">
            +
          </div>
        );
      }
    }
    return (
      <div className="avs">
        {items}
        {t > max && <em>+{t - max}</em>}
        {!t && <em>{TX('حدد الأسرّة')}</em>}
      </div>
    );
  };

  const greeting =
    hour < 12 ? TX('صباح الخير ☀️') : hour < 18 ? TX('نهارك سعيد 🌤️') : TX('مساء الخير 🌙');

  const availableMoveTargets = useMemo(() => {
    if (editingRoomNum === null) return [];
    const targets: { n: number; free: number }[] = [];
    for (let n = 1; n <= TOTAL_ROOMS; n++) {
      if (n === editingRoomNum) continue;
      const r = getRoom(n);
      if (r.beds > r.res.length) {
        targets.push({ n, free: r.beds - r.res.length });
      }
    }
    return targets;
  }, [editingRoomNum, getRoom]);

  return (
    <>
      <div className="wrap">
        <header className={`hero${isNight ? ' nt' : ''}`}>
          <div className="sun dc" />
          <div className="cloud dc" />
          <div className="cloud c2 dc" />

          <div className="tt">
            <b>{TX('إدارة غرف السكن')}</b>
            <span className="ctl">
              <span className={`st${synced ? '' : ' off'}`}>
                <i />
                <span>
                  {saving ? TX('جاري الحفظ...') : synced ? TX('كل شي محفوظ') : TX('محفوظ على هذا الجهاز فقط')}
                </span>
              </span>
              <button className="lg" type="button" onClick={handleAdminButton}>
                {adm ? TX('🔓 خروج الأدمن') : TX('🔐 دخول الأدمن')}
              </button>
              <button className="lg" type="button" onClick={toggleLang}>
                {lang === 'en' ? 'عربي' : 'English'}
              </button>
              <button className="ic" type="button" aria-label={TX('تبديل المظهر')} onClick={toggleTheme}>
                {themeMode === 'dark' ? '☀️' : '🌙'}
              </button>
            </span>
          </div>

          <div className="hb">
            <div className="ht">
              <h1>{greeting}</h1>
              <p className="sum">
                {!stats.tb && !stats.to ? (
                  TX('ابدأ بإضافة الأسرّة والسكان لكل غرفة، وبتصير الصورة كاملة قدامك، أو استورد ملف Excel جاهز.')
                ) : (
                  <>
                    {TX('يسكن ')}
                    <b>{stats.to}</b>
                    {TX(' شخص في ')}
                    <b>{stats.occ}</b>
                    {TX(' غرفة من ')}
                    <b>{TOTAL_ROOMS}</b>
                    {TX('، وفيه ')}
                    <b>{stats.fr}</b>
                    {TX(' سرير متاح.')}
                  </>
                )}
              </p>
            </div>

            <div className="ring">
              <svg viewBox="0 0 100 100">
                <circle className="rt" cx="50" cy="50" r="42" />
                <circle
                  className="rg"
                  cx="50"
                  cy="50"
                  r="42"
                  transform="rotate(-90 50 50)"
                  style={{ strokeDashoffset: 264 * (1 - stats.pct / 100) }}
                />
              </svg>
              <div>
                <b>{stats.pct}</b>
                <small>{TX('% إشغال')}</small>
              </div>
            </div>
          </div>
        </header>

        <label className="sr">
          <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round">
            <circle cx="11" cy="11" r="7" />
            <path d="m20 20-3.5-3.5" />
          </svg>
          <input
            ref={searchInputRef}
            type="search"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            placeholder={TX('ابحث بالاسم أو ID أو Staff أو الهاتف أو رقم الغرفة')}
          />
        </label>

        {searchResults && (
          <div className="res-box">
            <p className="hd">
              {searchResults.length
                ? TX('النتائج: ') + searchResults.length
                : TX('ما لقينا نتيجة. جرّب جزء من الاسم أو آخر أرقام الهاتف.')}
            </p>
            {searchResults.slice(0, 30).map(([n, p], idx) => (
              <div key={`${n}-${idx}`} className="hit" onClick={() => openRoom(n)}>
                <div className="pa" style={avatarColors(p.n)}>
                  {initialChar(p)}
                </div>
                <div className="m">
                  <b>{p.n || TX('(بدون اسم)')}</b>
                  <div className="sub">
                    {TX('غرفة ')}
                    {n}
                    {p.id ? ` • ID: ${p.id}` : ''}
                    {p.st ? ` • Staff: ${p.st}` : ''}
                  </div>
                </div>
                {p.ph && (
                  <>
                    <a
                      className="wa"
                      href={whatsappUrl(p.ph)}
                      target="_blank"
                      rel="noopener noreferrer"
                      onClick={(e) => e.stopPropagation()}
                    >
                      {TX('واتساب')}
                    </a>
                    <a className="call" href={`tel:${digitsOnly(p.ph)}`} onClick={(e) => e.stopPropagation()}>
                      📞 {p.ph}
                    </a>
                  </>
                )}
              </div>
            ))}
          </div>
        )}

        <div className="tabs">
          <button type="button" className={view === 'rooms' ? 'on' : ''} onClick={() => setView('rooms')}>
            {TX('🏠 الغرف')}
          </button>
          <button
            type="button"
            className={view === 'dir' ? 'on' : ''}
            onClick={() => {
              setOnlyMiss(false);
              setView('dir');
            }}
          >
            {TX('📒 دليل الهاتف')}
          </button>
          <span style={{ flex: 1 }} />
          {adm && stats.missingCount > 0 && (
            <button
              type="button"
              className="ex"
              onClick={() => {
                setOnlyMiss(true);
                setView('dir');
              }}
            >
              ⚠️ {stats.missingCount}
              {TX(' بيانات ناقصة')}
            </button>
          )}
          {adm && undoSnapshot && (
            <button type="button" className="ex" onClick={handleUndoImport}>
              {TX('↩️ تراجع عن الاستيراد')}
            </button>
          )}
          {adm && (
            <button
              type="button"
              className="ex"
              onClick={() => {
                setImpState(null);
                setImpOpen(true);
              }}
            >
              {TX('⬆️ استيراد Excel')}
            </button>
          )}
          <button type="button" className="ex" onClick={handleExport}>
            {TX('⬇️ تصدير Excel')}
          </button>
        </div>

        {view === 'rooms' && (
          <>
            <div className="flt">
              {(
                [
                  ['all', TX('الكل'), ''],
                  ['m', TX('فيها أسرّة متاحة'), 'var(--ok)'],
                  ['f', TX('ممتلئة'), 'var(--fc)'],
                  ['e', TX('فارغة'), 'var(--mut)'],
                ] as [FilterKind, string, string][]
              ).map(([k, label, color]) => (
                <button key={k} type="button" className={flt === k ? 'on' : ''} onClick={() => setFlt(k)}>
                  {color && <i style={{ background: color }} />}
                  {label} {stats.cnt[k]}
                </button>
              ))}
            </div>

            <div>
              {FLOORS.map(([a, z], fIdx) => {
                let fo = 0;
                let fb = 0;
                const floorRooms: Room[] = [];
                for (let n = a; n <= z; n++) {
                  const r = getRoom(n);
                  fo += r.res.length;
                  fb += r.beds;
                  floorRooms.push(r);
                }

                return (
                  <section key={fIdx} className="fl">
                    <div className="fh">
                      <b>
                        {TX('الطابق ')}
                        {fIdx + 1}
                      </b>
                      <span>
                        {fo}
                        {TX(' ساكن')}
                        {fb > 0 && fo >= fb ? TX(' • مكتمل 🎉') : ''}
                      </span>
                      <div className="pb">
                        <i style={{ width: `${fb ? Math.min(100, (fo / fb) * 100) : 0}%` }} />
                      </div>
                    </div>

                    <div className="rooms">
                      {floorRooms.map((r) => {
                        const o = r.res.length;
                        const s = roomStatus(r);
                        const dimmed = flt !== 'all' && flt !== s;
                        return (
                          <button
                            key={r.n}
                            type="button"
                            className={`room ${s}${dimmed ? ' dim' : ''}`}
                            title={r.res.map((p) => p.n || '—').join(TX('، '))}
                            onClick={() => openRoom(r.n)}
                          >
                            <div className="top">
                              <b>{r.n}</b>
                              <span className="tag">{roomTag(r)}</span>
                            </div>
                            {renderAvatars(r, 6)}
                            <small>
                              {o
                                ? (r.res[0].n || '—').split(' ')[0] + (o > 1 ? ` +${o - 1}` : '')
                                : TX('بانتظار ساكن')}
                            </small>
                          </button>
                        );
                      })}
                    </div>
                  </section>
                );
              })}
            </div>
          </>
        )}

        {view === 'dir' && (
          <div>
            {onlyMiss && (
              <button type="button" className="rm" onClick={() => setOnlyMiss(false)}>
                {TX('عرض الناقص فقط ✕')}
              </button>
            )}
            {directoryGroups.length === 0 ? (
              <p className="hd">{TX('ما في سكان بعد. أضف ساكن من أي غرفة وبيظهر هون.')}</p>
            ) : (
              directoryGroups.map((group) => (
                <React.Fragment key={group.letter}>
                  <div className="dh">{group.letter}</div>
                  {group.items.map(([n, p], idx) => (
                    <div key={`${n}-${idx}`} className="dr">
                      <div className="pa" style={avatarColors(p.n)}>
                        {initialChar(p)}
                      </div>
                      <div className="m">
                        <b>{p.n || TX('(بدون اسم)')}</b>
                        <div className="sub">
                          {[
                            p.id && `ID: ${p.id}`,
                            p.st && `Staff: ${p.st}`,
                            !digitsOnly(p.ph) && TX('⚠️ بدون هاتف'),
                            adm && !(p.id || '').trim() && TX('⚠️ بدون ID'),
                          ]
                            .filter(Boolean)
                            .join(' • ')}
                        </div>
                      </div>
                      <button type="button" className="rm" onClick={() => openRoom(n)}>
                        {TX('غرفة ')}
                        {n}
                      </button>
                      {p.ph && (
                        <>
                          <a
                            className="wa"
                            href={whatsappUrl(p.ph)}
                            target="_blank"
                            rel="noopener noreferrer"
                          >
                            {TX('واتساب')}
                          </a>
                          <a className="call" href={`tel:${digitsOnly(p.ph)}`}>
                            📞 {p.ph}
                          </a>
                        </>
                      )}
                    </div>
                  ))}
                </React.Fragment>
              ))
            )}
          </div>
        )}
      </div>

      {/* Room Detail / Edit Modal */}
      {editingRoomNum !== null && draft && (
        <div
          className="overlay"
          onClick={(e) => {
            if (e.target === e.currentTarget) closeRoom();
          }}
        >
          <div className="panel">
            <div className="ph">
              <div className="rn">{editingRoomNum}</div>
              <div>
                <div className="big">{renderAvatars(draft, 14)}</div>
                <div className="sub">
                  {draft.res.length > draft.beds
                    ? `${TX('⚠️ الساكنين (')}${draft.res.length}${TX(') أكثر من الأسرّة (')}${draft.beds})`
                    : `${TX('الساكنين ')}${draft.res.length}${TX(' • المتاح ')}${draft.beds - draft.res.length}`}
                  {draft.upd ? `${TX(' • آخر تعديل ')}${agoText(draft.upd)}` : ''}
                </div>
              </div>
              <button type="button" className="close-btn" aria-label={TX('إغلاق')} onClick={closeRoom}>
                ✕
              </button>
            </div>

            <div className="bdy">
              <div className="row">
                <span>{TX('عدد الأسرّة')}</span>
                <div className="step">
                  {adm && (
                    <button
                      type="button"
                      aria-label={TX('أنقص')}
                      onClick={() => setDraft({ ...draft, beds: Math.max(0, draft.beds - 1) })}
                    >
                      −
                    </button>
                  )}
                  <b>{draft.beds}</b>
                  {adm && (
                    <button
                      type="button"
                      aria-label={TX('زِد')}
                      onClick={() => setDraft({ ...draft, beds: Math.min(MAX_BEDS, draft.beds + 1) })}
                    >
                      +
                    </button>
                  )}
                </div>
              </div>

              <div>
                {draft.res.map((p, i) => {
                  const dupWarn =
                    (adm ? findDuplicateWarning(p, 'id', i) : '') || findDuplicateWarning(p, 'ph', i);
                  return (
                    <div key={i} className="p">
                      <div className="pn">
                        <div className="pa" style={avatarColors(p.n)}>
                          {initialChar(p)}
                        </div>
                        <span>
                          {TX('ساكن ')}
                          {i + 1}
                        </span>
                        {adm && availableMoveTargets.length > 0 && (
                          <select
                            className="mv"
                            value=""
                            onChange={(e) => {
                              if (e.target.value) void handleMoveResident(i, Number(e.target.value));
                            }}
                          >
                            <option value="">{TX('نقل ⇄')}</option>
                            {availableMoveTargets.map((t) => (
                              <option key={t.n} value={t.n}>
                                {TX('غرفة ')}
                                {t.n}
                                {TX(' (متاح ')}
                                {t.free})
                              </option>
                            ))}
                          </select>
                        )}
                        {adm && (
                          <button
                            type="button"
                            className="x"
                            onClick={() => {
                              const nextRes = draft.res.filter((_, idx) => idx !== i);
                              setDraft({ ...draft, res: nextRes });
                            }}
                          >
                            {TX('حذف')}
                          </button>
                        )}
                      </div>

                      <input
                        className="w"
                        type="text"
                        readOnly={!adm}
                        placeholder={TX('الاسم الكامل')}
                        value={p.n || ''}
                        onChange={(e) => {
                          const nextRes = [...draft.res];
                          nextRes[i] = { ...p, n: e.target.value };
                          setDraft({ ...draft, res: nextRes });
                        }}
                      />

                      {adm && (
                        <input
                          type="text"
                          placeholder="ID"
                          value={p.id || ''}
                          onChange={(e) => {
                            const nextRes = [...draft.res];
                            nextRes[i] = { ...p, id: e.target.value };
                            setDraft({ ...draft, res: nextRes });
                          }}
                        />
                      )}

                      <input
                        className={adm ? '' : 'w'}
                        type="text"
                        readOnly={!adm}
                        placeholder="Staff"
                        value={p.st || ''}
                        onChange={(e) => {
                          const nextRes = [...draft.res];
                          nextRes[i] = { ...p, st: e.target.value };
                          setDraft({ ...draft, res: nextRes });
                        }}
                      />

                      <input
                        className="w"
                        type="tel"
                        readOnly={!adm}
                        placeholder={TX('رقم الهاتف')}
                        value={p.ph || ''}
                        onChange={(e) => {
                          const nextRes = [...draft.res];
                          nextRes[i] = { ...p, ph: e.target.value };
                          setDraft({ ...draft, res: nextRes });
                        }}
                      />

                      {dupWarn && <div className="dw">{dupWarn}</div>}
                    </div>
                  );
                })}
              </div>

              {adm && (
                <button
                  type="button"
                  className="add"
                  onClick={() =>
                    setDraft({
                      ...draft,
                      res: [...draft.res, { n: '', id: '', st: '', ph: '' }],
                    })
                  }
                >
                  {TX('+ إضافة ساكن')}
                </button>
              )}
            </div>

            <div className="acts">
              {adm && (
                <button type="button" className="b" onClick={handleSaveRoom}>
                  {TX('حفظ الغرفة')}
                </button>
              )}
              <button type="button" className="b g" onClick={closeRoom}>
                {adm ? TX('إلغاء') : TX('إغلاق')}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Excel Import Modal */}
      {impOpen && adm && (
        <div
          className="overlay"
          onClick={(e) => {
            if (e.target === e.currentTarget) setImpOpen(false);
          }}
        >
          <div className="panel">
            <div className="ph">
              <div className="rn">📥</div>
              <div>
                <b>{TX('استيراد من Excel')}</b>
                <div className="sub">{TX('ملف xlsx أو xls أو csv، وأول ورقة بتنقرأ')}</div>
              </div>
              <button
                type="button"
                className="close-btn"
                aria-label={TX('إغلاق')}
                onClick={() => setImpOpen(false)}
              >
                ✕
              </button>
            </div>

            <div className="bdy">
              {!impState ? (
                <div>
                  <button type="button" className="drop" onClick={() => fileInputRef.current?.click()}>
                    {TX('📄 اضغط لاختيار ملف Excel أو اسحبه وأفلته هون')}
                  </button>
                  <input
                    ref={fileInputRef}
                    type="file"
                    accept=".xlsx,.xls,.csv"
                    hidden
                    onChange={(e) => {
                      const f = e.target.files?.[0];
                      if (f) void readImportFile(f);
                    }}
                  />
                  <button type="button" className="add" onClick={handleDownloadTemplate}>
                    {TX('⬇️ تنزيل قالب جاهز')}
                  </button>
                </div>
              ) : (
                <div>
                  <div className="sub">
                    📄 {impState.fileName}
                    {TX(' • ورقة: ')}
                    {impState.activeSheet} • {impState.data.length}
                    {TX(' صف')}
                  </div>

                  {impState.sheetNames.length > 1 && (
                    <div className="row" style={{ marginTop: 10 }}>
                      <span>{TX('الورقة')}</span>
                      <select
                        value={impState.activeSheet}
                        onChange={(e) => handleSelectSheet(e.target.value)}
                      >
                        {impState.sheetNames.map((s) => (
                          <option key={s} value={s}>
                            {s}
                          </option>
                        ))}
                      </select>
                    </div>
                  )}

                  <div className="mp">
                    {FLD.map(([k, label]) => (
                      <React.Fragment key={k}>
                        <span>{TX(label)}</span>
                        <select
                          value={impState.map[k] ?? -1}
                          onChange={(e) =>
                            setImpState({
                              ...impState,
                              map: { ...impState.map, [k]: Number(e.target.value) },
                            })
                          }
                        >
                          <option value={-1}>{TX('— بدون —')}</option>
                          {impState.cols.map((c, idx) => (
                            <option key={idx} value={idx}>
                              {c}
                            </option>
                          ))}
                        </select>
                      </React.Fragment>
                    ))}
                  </div>

                  <div className="row">
                    <span>{TX('طريقة الاستيراد')}</span>
                    <select value={impMode} onChange={(e) => setImpMode(e.target.value as 'add' | 'rep')}>
                      <option value="add">{TX('إضافة للموجود')}</option>
                      <option value="rep">{TX('استبدال كل السكان')}</option>
                    </select>
                  </div>

                  <label className="chk">
                    <input
                      type="checkbox"
                      checked={impGrow}
                      onChange={(e) => setImpGrow(e.target.checked)}
                    />
                    {TX('زيّد الأسرّة تلقائياً إذا السكان أكثر منها')}
                  </label>

                  {impPreview && (
                    <div className="ilog">
                      <p className="gd">
                        {TX('✅ جاهز: ')}
                        {impPreview.ok.length}
                        {TX(' ساكن في ')}
                        {impPreview.roomCount}
                        {TX(' غرفة')}
                      </p>
                      {impPreview.bad.length > 0 && (
                        <p className="bd">
                          {TX('⚠️ تم تجاهل ')}
                          {impPreview.bad.length}
                          {TX(' صف: ')}
                          {impPreview.bad.slice(0, 3).join(' • ')}
                          {impPreview.bad.length > 3 ? ' …' : ''}
                        </p>
                      )}
                      {impPreview.dupCount > 0 && (
                        <p className="bd">
                          ⚠️ {impPreview.dupCount}
                          {TX(' رقم/ID مكرر داخل الملف')}
                        </p>
                      )}
                      {impPreview.ok.slice(0, 3).map((e, idx) => (
                        <div key={idx} className="dr">
                          <div className="pa" style={avatarColors(e.n)}>
                            {initialChar(e)}
                          </div>
                          <div className="m">
                            <b>{e.n || '—'}</b>
                            <div className="sub">
                              {TX('غرفة ')}
                              {e.room}
                              {e.ph ? ` • ${e.ph}` : ''}
                              {e.id ? ` • ID: ${e.id}` : ''}
                            </div>
                          </div>
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              )}
            </div>

            <div className="acts">
              <button
                type="button"
                className="b"
                disabled={!impPreview || (!impPreview.ok.length && !impPreview.bo.length)}
                onClick={handleApplyImport}
              >
                {TX('استيراد')}
              </button>
              <button type="button" className="b g" onClick={() => setImpOpen(false)}>
                {TX('إلغاء')}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Admin Login Modal */}
      {loginOpen && (
        <div
          className="overlay"
          onClick={(e) => {
            if (e.target === e.currentTarget) setLoginOpen(false);
          }}
        >
          <form className="panel" onSubmit={handleLoginSubmit}>
            <div className="ph">
              <div className="rn">🔐</div>
              <div>
                <b>{TX('دخول الأدمن')}</b>
                <div className="sub">{TX('أدخل كلمة المرور للتعديل')}</div>
              </div>
              <button
                type="button"
                className="close-btn"
                aria-label={TX('إغلاق')}
                onClick={() => setLoginOpen(false)}
              >
                ✕
              </button>
            </div>
            <div className="bdy">
              <input
                className="login-input"
                type="password"
                autoFocus
                autoComplete="current-password"
                placeholder={TX('كلمة المرور')}
                value={loginPassword}
                onChange={(e) => setLoginPassword(e.target.value)}
              />
              {loginError && <div className="dw">{loginError}</div>}
            </div>
            <div className="acts">
              <button type="submit" className="b" disabled={loginBusy}>
                {TX('دخول')}
              </button>
              <button type="button" className="b g" onClick={() => setLoginOpen(false)}>
                {TX('إلغاء')}
              </button>
            </div>
          </form>
        </div>
      )}

      {toastMsg && <div className="toast">{toastMsg}</div>}
    </>
  );
}

