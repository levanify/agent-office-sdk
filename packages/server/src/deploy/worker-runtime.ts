import type { ForkOptions } from 'node:child_process'

const usualTarget = 1_000_000_000
export const workerRuntime = (megabytes: number): ForkOptions => ({
  execArgv: ['--no-env-file', '--no-install'],
  serialization: 'advanced',
  env: {
    BUN_BE_BUN: '1',
    BUN_JSC_useFTLJIT: 'false',
    BUN_JSC_forceRAMSize: String(Math.min(usualTarget, megabytes * 500_000)),
  },
  stdio: ['ignore', 'ignore', 'inherit', 'ipc'],
})
