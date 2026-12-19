import { availableParallelism, loadavg } from 'node:os'
import { defineConfig } from 'vitest/config'

const measured = 'packages/checks/src/speed/**', alone = process.env['SPEED'] === 'yes'
const freeProcessors = Math.round(availableParallelism() - (loadavg()[0] ?? 0)), workers = alone ? 1 : Math.min(6, Math.max(2, freeProcessors))
export default defineConfig({
  test: { include: alone ? [`${measured}/*.test.ts`] : ['packages/*/src/**/*.{test,cases}.{ts,tsx}', 'app/src/**/*.test.{ts,tsx}'], exclude: ['**/node_modules/**', 'experiments/**', 'reference/**', ...(alone ? [] : [measured])], maxWorkers: workers, testTimeout: 30_000, pool: 'threads' },
})
