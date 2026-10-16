import { defineMiddleware } from 'astro:middleware';
import { env } from 'cloudflare:workers';

// Cloudflare Access chắn ở ngoài; đây là lớp thứ 2: chỉ email chủ mới qua.
// OWNER_EMAIL không đặt (dev local) → cho qua.
export const onRequest = defineMiddleware((ctx, next) => {
  const owner = (env as { OWNER_EMAIL?: string }).OWNER_EMAIL;
  if (!owner) return next();
  const email = ctx.request.headers.get('cf-access-authenticated-user-email') ?? '';
  if (email.toLowerCase() !== owner.toLowerCase()) return new Response('Forbidden', { status: 403 });
  return next();
});
