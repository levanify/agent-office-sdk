import type { ForkOptions } from 'node:child_process'

export const workerRuntime = (megabytes: number): ForkOptions => ({
  execArgv: ['--no-env-file', '--no-install'],
  serialization: 'advanced',
  env: { BUN_BE_BUN: '1', BUN_JSC_useFTLJIT: 'false', BUN_JSC_forceRAMSize: String(megabytes * 500_000) },
  stdio: ['ignore', 'ignore', 'inherit', 'ipc'],
})
