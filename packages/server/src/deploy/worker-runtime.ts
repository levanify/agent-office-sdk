import type { ForkOptions } from 'node:child_process'

const shareOfHeap = 0.75,
  compiled = 'NODE_COMPILE_CACHE'
export function workerRuntime(megabytes: number): ForkOptions {
  const folder = process.env[compiled]
  return {
    execArgv: ['--expose-gc', `--max-old-space-size=${Math.floor(megabytes * shareOfHeap)}`],
    serialization: 'advanced',
    env: folder === undefined ? {} : { [compiled]: folder },
    stdio: ['ignore', 'ignore', 'inherit', 'ipc'],
  }
}
