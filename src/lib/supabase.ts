import { createClient, type SupabaseClient } from '@supabase/supabase-js';
import type { Room, RoomsMap } from './types';

function getSupabaseEnv() {
  const url = process.env.NEXT_PUBLIC_SUPABASE_URL;
  const key = process.env.NEXT_PUBLIC_SUPABASE_PUBLISHABLE_KEY;
  if (!url || !key) {
    throw new Error('Missing NEXT_PUBLIC_SUPABASE_URL or NEXT_PUBLIC_SUPABASE_PUBLISHABLE_KEY');
  }
  return { url, key };
}

export function getPublicSupabase(): SupabaseClient {
  const { url, key } = getSupabaseEnv();
  return createClient(url, key, {
    auth: { persistSession: false, autoRefreshToken: false },
  });
}

let cachedAdminToken: { accessToken: string; expiresAt: number } | null = null;

async function getAdminAccessToken(): Promise<string> {
  const now = Math.floor(Date.now() / 1000);
  if (cachedAdminToken && cachedAdminToken.expiresAt - 60 > now) {
    return cachedAdminToken.accessToken;
  }

  const email = process.env.SUPABASE_ADMIN_EMAIL;
  const password = process.env.SUPABASE_ADMIN_PASSWORD;
  if (!email || !password) {
    throw new Error('Missing SUPABASE_ADMIN_EMAIL or SUPABASE_ADMIN_PASSWORD');
  }

  const client = getPublicSupabase();
  const { data, error } = await client.auth.signInWithPassword({ email, password });
  if (error || !data.session) {
    throw new Error(`Supabase admin sign-in failed: ${error?.message || 'no session'}`);
  }

  cachedAdminToken = {
    accessToken: data.session.access_token,
    expiresAt: data.session.expires_at ?? now + 3000,
  };
  return cachedAdminToken.accessToken;
}

export async function getAdminSupabase(): Promise<SupabaseClient> {
  const { url, key } = getSupabaseEnv();
  const token = await getAdminAccessToken();
  return createClient(url, key, {
    auth: { persistSession: false, autoRefreshToken: false },
    global: {
      headers: {
        Authorization: `Bearer ${token}`,
      },
    },
  });
}

interface RoomRow {
  room_number: number;
  beds: number;
  updated_at: string;
}

interface ResidentRow {
  id: number;
  room_number: number;
  position: number;
  name: string;
  staff_id: string;
  phone: string;
}

interface SecretRow {
  resident_id: number;
  national_id: string;
}

export async function loadRoomsFromSupabase(isAdmin: boolean): Promise<RoomsMap> {
  const showIdPublic = process.env.SHOW_ID_PUBLIC === 'true';
  const includeSecrets = isAdmin || showIdPublic;
  const supabase = includeSecrets ? await getAdminSupabase() : getPublicSupabase();

  const [roomsRes, residentsRes, secretsRes] = await Promise.all([
    supabase
      .from('rooms')
      .select('room_number, beds, updated_at')
      .order('room_number', { ascending: true }),
    supabase
      .from('residents')
      .select('id, room_number, position, name, staff_id, phone')
      .order('room_number', { ascending: true })
      .order('position', { ascending: true })
      .order('id', { ascending: true }),
    includeSecrets
      ? supabase.from('resident_secrets').select('resident_id, national_id')
      : Promise.resolve({ data: null, error: null }),
  ]);

  if (roomsRes.error) throw new Error(`Failed to load rooms: ${roomsRes.error.message}`);
  if (residentsRes.error) throw new Error(`Failed to load residents: ${residentsRes.error.message}`);
  if (secretsRes.error) throw new Error(`Failed to load resident secrets: ${secretsRes.error.message}`);

  const secretMap = new Map<number, string>();
  if (secretsRes.data) {
    for (const row of secretsRes.data as SecretRow[]) {
      secretMap.set(row.resident_id, row.national_id);
    }
  }

  const rooms: RoomsMap = {};
  for (const row of (roomsRes.data ?? []) as RoomRow[]) {
    rooms[row.room_number] = {
      n: row.room_number,
      beds: Math.max(0, row.beds || 0),
      res: [],
      upd: row.updated_at ? new Date(row.updated_at).getTime() : 0,
    };
  }

  for (const row of (residentsRes.data ?? []) as ResidentRow[]) {
    if (!rooms[row.room_number]) {
      rooms[row.room_number] = { n: row.room_number, beds: 0, res: [], upd: 0 };
    }
    const resident: { n: string; st: string; ph: string; id?: string } = {
      n: row.name || '',
      st: row.staff_id || '',
      ph: row.phone || '',
    };
    if (includeSecrets) {
      resident.id = secretMap.get(row.id) ?? '';
    }
    rooms[row.room_number].res.push(resident);
  }

  return rooms;
}

export async function saveRoomsToSupabase(rooms: Room[]): Promise<void> {
  const supabase = await getAdminSupabase();
  const { error } = await supabase.rpc('save_rooms_batch', { payload: rooms });
  if (error) {
    // If token was rejected/expired, clear cache and retry once
    if (error.message.toLowerCase().includes('jwt') || error.code === '42501') {
      cachedAdminToken = null;
      const retryClient = await getAdminSupabase();
      const retry = await retryClient.rpc('save_rooms_batch', { payload: rooms });
      if (retry.error) throw new Error(`Failed to save rooms: ${retry.error.message}`);
      return;
    }
    throw new Error(`Failed to save rooms: ${error.message}`);
  }
}

