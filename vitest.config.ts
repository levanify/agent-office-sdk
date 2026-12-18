import { defineConfig } from 'vitest/config'

export default defineConfig({
  test: { include: ['packages/*/src/**/*.{test,cases}.{ts,tsx}', 'app/src/**/*.test.{ts,tsx}'], exclude: ['**/node_modules/**', 'experiments/**', 'reference/**'], testTimeout: 30_000, pool: 'threads' },
})
