import { NextResponse } from 'next/server';
import { isAdminRequest } from '@/lib/auth';
import { loadRoomsFromSupabase, saveRoomsToSupabase } from '@/lib/supabase';
import { sanitizeRoom, TOTAL_ROOMS, type Room } from '@/lib/types';

export const dynamic = 'force-dynamic';

export async function GET() {
  try {
    const admin = await isAdminRequest();
    const rooms = await loadRoomsFromSupabase(admin);
    return NextResponse.json(
      { ok: true, admin, rooms },
      { headers: { 'Cache-Control': 'no-store' } }
    );
  } catch (err) {
    console.error('GET /api/rooms error:', err);
    return NextResponse.json({ ok: false, err: 'server' }, { status: 500 });
  }
}

export async function POST(request: Request) {
  try {
    const admin = await isAdminRequest();
    if (!admin) {
      return NextResponse.json({ ok: false, err: 'auth' }, { status: 401 });
    }

    let body: { rooms?: unknown };
    try {
      body = (await request.json()) as { rooms?: unknown };
    } catch {
      return NextResponse.json({ ok: false, err: 'bad' }, { status: 400 });
    }

    const list = Array.isArray(body.rooms) ? body.rooms.slice(0, TOTAL_ROOMS) : [];
    const clean = list.map(sanitizeRoom).filter((r): r is Room => r !== null);
    if (!clean.length) {
      return NextResponse.json({ ok: false, err: 'bad' }, { status: 400 });
    }

    await saveRoomsToSupabase(clean);
    return NextResponse.json({ ok: true });
  } catch (err) {
    console.error('POST /api/rooms error:', err);
    return NextResponse.json({ ok: false, err: 'server' }, { status: 500 });
  }
}

