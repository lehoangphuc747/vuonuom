import { defineMiddleware } from 'astro:middleware';
import { env } from 'cloudflare:workers';

// Cloudflare Access chắn ở ngoài; đây là lớp thứ 2: chỉ email trong danh sách mới qua.
// OWNER_EMAIL = "a@x.com,b@y.com" (cách nhau bằng dấu phẩy). Không đặt (dev local) → cho qua.
export const onRequest = defineMiddleware((ctx, next) => {
  const raw = (env as { OWNER_EMAIL?: string }).OWNER_EMAIL;
  if (!raw) return next();
  const allowed = raw.split(',').map((e) => e.trim().toLowerCase()).filter(Boolean);
  const email = (ctx.request.headers.get('cf-access-authenticated-user-email') ?? '').toLowerCase();
  if (!allowed.includes(email)) return new Response('Forbidden', { status: 403 });
  return next();
});
