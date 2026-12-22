import { fileURLToPath } from 'node:url';
import { defineConfig } from 'vitest/config';

export default defineConfig({
  resolve: {
    // `@/*` → `src/*`, matching tsconfig paths, for test imports.
    alias: {
      '@': fileURLToPath(new URL('./src', import.meta.url)),
    },
  },
  test: {
    include: ['tests/**/*.test.ts'],
    // No test downloads the Noto Emoji face (see the file).
    setupFiles: ['tests/setup/no-emoji-download.ts'],
    globals: false,
  },
});
