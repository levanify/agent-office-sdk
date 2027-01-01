import type { ForkOptions } from 'node:child_process'

const shareOfHeap = 0.75
export const workerRuntime = (megabytes: number): ForkOptions => ({
  execArgv: ['--expose-gc', `--max-old-space-size=${Math.floor(megabytes * shareOfHeap)}`],
  serialization: 'advanced',
  env: {},
  stdio: ['ignore', 'ignore', 'inherit', 'ipc'],
})
