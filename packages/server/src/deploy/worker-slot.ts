import { readFileSync, rmSync } from 'node:fs'
import { workerService } from './worker-service.ts'

const memory = (file: string): string => readFileSync('/sys/fs/cgroup/memory.' + file, 'utf8').trim()
const kills = (): number => {
  const value = Number(/^oom_kill (\d+)$/m.exec(memory('events.local'))?.[1])
  if (!Number.isSafeInteger(value)) throw new Error('Worker memory events unavailable')
  return value
}
if (memory('max') !== '2147483648' || memory('swap.max') !== '0') throw new Error('Require a 2048 MiB worker cgroup with swap disabled')
kills()
const path = '/worker/work'
rmSync(path, { force: true })
process.umask(0o077)
workerService(kills).listen(path)
