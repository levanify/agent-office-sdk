import { defineConfig } from 'vitest/config'

const measured = 'packages/checks/src/speed/**', alone = process.env['SPEED'] === 'yes'
export default defineConfig({
  test: { include: alone ? [`${measured}/*.test.ts`] : ['packages/*/src/**/*.{test,cases}.{ts,tsx}', 'app/src/**/*.test.{ts,tsx}'], exclude: ['**/node_modules/**', 'experiments/**', 'reference/**', ...(alone ? [] : [measured])], maxWorkers: alone ? 1 : 6, testTimeout: 30_000, pool: 'threads' },
})
