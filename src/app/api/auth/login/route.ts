import { NextResponse } from 'next/server';
import {
  checkRateLimit,
  clearFailedLogins,
  createAdminSessionToken,
  recordFailedLogin,
  SESSION_COOKIE_NAME,
  SESSION_COOKIE_OPTIONS,
  verifyAdminPassword,
} from '@/lib/auth';

export const dynamic = 'force-dynamic';

function getClientKey(request: Request): string {
  const fwd = request.headers.get('x-forwarded-for');
  if (fwd) return fwd.split(',')[0].trim();
  return request.headers.get('x-real-ip') || 'global';
}

export async function POST(request: Request) {
  try {
    const key = getClientKey(request);
    if (checkRateLimit(key)) {
      return NextResponse.json({ ok: false, err: 'locked' }, { status: 429 });
    }

    let body: { password?: unknown };
    try {
      body = (await request.json()) as { password?: unknown };
    } catch {
      return NextResponse.json({ ok: false, err: 'bad' }, { status: 400 });
    }

    const status = verifyAdminPassword(String(body.password ?? ''));
    if (status === 'nopass') {
      return NextResponse.json({ ok: false, err: 'nopass' }, { status: 503 });
    }
    if (status === 'bad') {
      recordFailedLogin(key);
      await new Promise((resolve) => setTimeout(resolve, 800));
      return NextResponse.json({ ok: false, err: 'bad' }, { status: 401 });
    }

    clearFailedLogins(key);
    const token = createAdminSessionToken();
    const res = NextResponse.json({ ok: true });
    res.cookies.set(SESSION_COOKIE_NAME, token, SESSION_COOKIE_OPTIONS);
    return res;
  } catch (err) {
    console.error('POST /api/auth/login error:', err);
    return NextResponse.json({ ok: false, err: 'server' }, { status: 500 });
  }
}

