import type { ForkOptions } from 'node:child_process'

export const workerRuntime = (): ForkOptions => ({
  execArgv: ['--no-env-file', '--no-install'],
  serialization: 'advanced',
  env: { BUN_BE_BUN: '1', BUN_JSC_useFTLJIT: 'false', BUN_JSC_forceRAMSize: '1000000000' },
  stdio: ['ignore', 'ignore', 'inherit', 'ipc'],
})
