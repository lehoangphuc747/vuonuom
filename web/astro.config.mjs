// @ts-check
import { defineConfig } from 'astro/config';
import cloudflare from '@astrojs/cloudflare';
import tailwindcss from '@tailwindcss/vite';

export default defineConfig({
  output: 'server',
  // Nạp trước trang khi chạm/di chuột vào liên kết → bấm là vào gần như ngay.
  prefetch: { prefetchAll: false, defaultStrategy: 'tap' },
  adapter: cloudflare({ imageService: 'passthrough' }),
  vite: { plugins: [tailwindcss()] },
});
