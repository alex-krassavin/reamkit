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
    // No test downloads anything (see the file).
    setupFiles: ['tests/setup/no-downloads.ts'],
    globals: false,
  },
});
