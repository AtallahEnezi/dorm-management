export interface Resident {
  n: string;
  id?: string;
  st: string;
  ph: string;
}

export interface Room {
  n: number;
  beds: number;
  res: Resident[];
  upd: number;
}

export type RoomsMap = Record<number, Room>;

export const TOTAL_ROOMS = 41;
export const FLOORS: readonly [number, number][] = [
  [1, 11],
  [12, 21],
  [22, 31],
  [32, 41],
];
export const MAX_BEDS = 30;
export const MAX_RESIDENTS = 40;

export function getFloor(roomNumber: number): number {
  return FLOORS.findIndex(([a, z]) => roomNumber >= a && roomNumber <= z) + 1;
}

export function sanitizeRoom(input: unknown): Room | null {
  if (!input || typeof input !== 'object') return null;
  const raw = input as Record<string, unknown>;
  const n = parseInt(String(raw.n ?? ''), 10);
  if (!(n >= 1 && n <= TOTAL_ROOMS)) return null;

  const cleanStr = (v: unknown) => String(v ?? '').trim().slice(0, 120);
  const rawRes = Array.isArray(raw.res) ? raw.res.slice(0, MAX_RESIDENTS) : [];
  const res: Resident[] = rawRes
    .map((item) => {
      const p = (item && typeof item === 'object' ? item : {}) as Record<string, unknown>;
      return {
        n: cleanStr(p.n),
        id: cleanStr(p.id),
        st: cleanStr(p.st),
        ph: cleanStr(p.ph),
      };
    })
    .filter((p) => p.n || p.id || p.st || p.ph);

  const beds = Math.min(MAX_BEDS, Math.max(0, parseInt(String(raw.beds ?? 0), 10) || 0));
  const updNum = Number(raw.upd);
  const upd = Number.isFinite(updNum) && updNum > 0 ? updNum : Date.now();

  return { n, beds, res, upd };
}

