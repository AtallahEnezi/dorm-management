import crypto from 'crypto';
import { cookies } from 'next/headers';

export const SESSION_COOKIE_NAME = 'dorm_admin_session';
const SESSION_TTL_SECONDS = 6 * 60 * 60; // 6 hours
const MAX_FAILS = 10;
const LOCK_MS = 15 * 60 * 1000; // 15 minutes

// In-memory brute-force tracker per IP (best-effort on serverless, protects against rapid guessing)
const failTracker = new Map<string, { count: number; lockedUntil: number }>();

function getSessionSecret(): string {
  const secret = process.env.ADMIN_SESSION_SECRET || process.env.ADMIN_PASSWORD;
  if (!secret) {
    throw new Error('ADMIN_SESSION_SECRET or ADMIN_PASSWORD is not configured');
  }
  return secret;
}

function signPayload(payloadB64: string): string {
  return crypto
    .createHmac('sha256', getSessionSecret())
    .update(payloadB64)
    .digest('base64url');
}

export function createAdminSessionToken(): string {
  const payload = {
    role: 'admin',
    exp: Math.floor(Date.now() / 1000) + SESSION_TTL_SECONDS,
    nonce: crypto.randomBytes(12).toString('base64url'),
  };
  const payloadB64 = Buffer.from(JSON.stringify(payload), 'utf8').toString('base64url');
  const sig = signPayload(payloadB64);
  return `${payloadB64}.${sig}`;
}

export function verifyAdminSessionToken(token: string | undefined | null): boolean {
  if (!token || typeof token !== 'string') return false;
  const parts = token.split('.');
  if (parts.length !== 2) return false;
  const [payloadB64, sig] = parts;
  if (!payloadB64 || !sig) return false;

  try {
    const expected = signPayload(payloadB64);
    const sigBuf = Buffer.from(sig, 'utf8');
    const expBuf = Buffer.from(expected, 'utf8');
    if (sigBuf.length !== expBuf.length || !crypto.timingSafeEqual(sigBuf, expBuf)) {
      return false;
    }
    const payload = JSON.parse(Buffer.from(payloadB64, 'base64url').toString('utf8')) as {
      role?: string;
      exp?: number;
    };
    return payload.role === 'admin' && typeof payload.exp === 'number' && payload.exp > Math.floor(Date.now() / 1000);
  } catch {
    return false;
  }
}

export async function isAdminRequest(): Promise<boolean> {
  try {
    const cookieStore = await cookies();
    const token = cookieStore.get(SESSION_COOKIE_NAME)?.value;
    return verifyAdminSessionToken(token);
  } catch {
    return false;
  }
}

export function verifyAdminPassword(password: string): 'ok' | 'nopass' | 'bad' {
  const expected = process.env.ADMIN_PASSWORD;
  if (!expected) return 'nopass';
  const a = crypto.createHash('sha256').update(String(password || '')).digest();
  const b = crypto.createHash('sha256').update(expected).digest();
  return crypto.timingSafeEqual(a, b) ? 'ok' : 'bad';
}

export function checkRateLimit(key: string): boolean {
  const entry = failTracker.get(key);
  if (!entry) return false;
  if (Date.now() > entry.lockedUntil && entry.count >= MAX_FAILS) {
    failTracker.delete(key);
    return false;
  }
  return entry.count >= MAX_FAILS;
}

export function recordFailedLogin(key: string): void {
  const now = Date.now();
  const entry = failTracker.get(key);
  if (!entry || (entry.lockedUntil > 0 && now > entry.lockedUntil)) {
    failTracker.set(key, { count: 1, lockedUntil: 0 });
    return;
  }
  const nextCount = entry.count + 1;
  failTracker.set(key, {
    count: nextCount,
    lockedUntil: nextCount >= MAX_FAILS ? now + LOCK_MS : 0,
  });
}

export function clearFailedLogins(key: string): void {
  failTracker.delete(key);
}

export const SESSION_COOKIE_OPTIONS = {
  httpOnly: true,
  secure: process.env.NODE_ENV === 'production',
  sameSite: 'lax' as const,
  path: '/',
  maxAge: SESSION_TTL_SECONDS,
};

