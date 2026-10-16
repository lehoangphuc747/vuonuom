import { defineMiddleware } from 'astro:middleware';
import { env } from 'cloudflare:workers';

// Cloudflare Access chắn ở ngoài; đây là lớp thứ 2: kiểm tra JWT Access (chữ ký, aud, hạn)
// và email trong danh sách OWNER_EMAIL = "a@x.com,b@y.com" (phẩy/khoảng trắng/xuống dòng đều được). Không đặt (dev local) → cho qua.
type Env = { OWNER_EMAIL?: string; ACCESS_TEAM?: string; ACCESS_AUD?: string };

const b64url = (s: string) => Uint8Array.from(atob(s.replace(/-/g, '+').replace(/_/g, '/')), (c) => c.charCodeAt(0));
let jwks: { at: number; keys: JsonWebKey[] } | null = null;

async function accessEmail(req: Request, e: Env): Promise<string | null> {
  const cookie = req.headers.get('cookie')?.match(/CF_Authorization=([^;]+)/)?.[1];
  const token = req.headers.get('cf-access-jwt-assertion') ?? cookie;
  if (!token || !e.ACCESS_TEAM || !e.ACCESS_AUD) return null;
  const [h, p, sig] = token.split('.');
  if (!sig) return null;
  const header = JSON.parse(new TextDecoder().decode(b64url(h)));
  // ponytail: cache khóa 1 giờ trong bộ nhớ isolate; đủ vì Cloudflare xoay khóa rất thưa.
  if (!jwks || Date.now() - jwks.at > 3600_000) {
    const r = await fetch(`https://${e.ACCESS_TEAM}.cloudflareaccess.com/cdn-cgi/access/certs`);
    jwks = { at: Date.now(), keys: ((await r.json()) as { keys: JsonWebKey[] }).keys };
  }
  const jwk = jwks.keys.find((k) => (k as { kid?: string }).kid === header.kid);
  if (!jwk) return null;
  const key = await crypto.subtle.importKey('jwk', jwk, { name: 'RSASSA-PKCS1-v1_5', hash: 'SHA-256' }, false, ['verify']);
  const ok = await crypto.subtle.verify('RSASSA-PKCS1-v1_5', key, b64url(sig), new TextEncoder().encode(`${h}.${p}`));
  if (!ok) return null;
  const claims = JSON.parse(new TextDecoder().decode(b64url(p)));
  const aud = [claims.aud].flat();
  if (!aud.includes(e.ACCESS_AUD) || claims.exp * 1000 < Date.now()) return null;
  return String(claims.email ?? '').toLowerCase();
}

export const onRequest = defineMiddleware(async (ctx, next) => {
  const e = env as Env;
  if (!e.OWNER_EMAIL) return next();
  const allowed = e.OWNER_EMAIL.split(/[\s,;]+/).map((x) => x.trim().toLowerCase()).filter(Boolean);
  const email = await accessEmail(ctx.request, e).catch(() => null);
  if (!email || !allowed.includes(email)) return new Response('Forbidden', { status: 403 });
  return next();
});
