import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { defineConfig } from 'vitest/config'

export default defineConfig({
  root: process.cwd(),
  cacheDir: join(tmpdir(), 'agent-office-tests'),
  test: {
    cache: false,
    include: ['packages/*/src/**/*.{test,cases}.{ts,tsx}', 'app/src/**/*.test.{ts,tsx}'],
    exclude: ['**/node_modules/**'],
    pool: 'forks',
    testTimeout: 30_000,
    hookTimeout: 30_000,
    teardownTimeout: 30_000,
  },
})
