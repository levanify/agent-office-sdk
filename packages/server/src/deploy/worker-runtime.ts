import type { ForkOptions } from 'node:child_process'
import { getCompileCacheDir } from 'node:module'

const shareOfHeap = 0.75
export function workerRuntime(megabytes: number): ForkOptions {
  const folder = getCompileCacheDir()
  return {
    execArgv: ['--expose-gc', `--max-old-space-size=${Math.floor(megabytes * shareOfHeap)}`],
    serialization: 'advanced',
    env: folder === undefined ? {} : { NODE_COMPILE_CACHE: folder },
    stdio: ['ignore', 'ignore', 'inherit', 'ipc'],
  }
}
