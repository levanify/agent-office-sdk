import { readFileSync, rmSync } from 'node:fs'
import type { EngineChoice } from './rust-engine.ts'
import { usualMegabytes } from './worker-memory.ts'
import { workerService } from './worker-service.ts'

const memory = (file: string): string => readFileSync('/sys/fs/cgroup/memory.' + file, 'utf8').trim()
const kills = (): number => {
  const value = Number(/^oom_kill (\d+)$/m.exec(memory('events.local'))?.[1])
  if (!Number.isSafeInteger(value)) throw new Error('Worker memory events unavailable')
  return value
}
function megabytesHere(): number {
  const all = Number(memory('max')) / 1024 ** 2
  if (Number.isInteger(all) && all >= usualMegabytes && memory('swap.max') === '0') return all
  throw new Error(`Require a worker cgroup of at least ${usualMegabytes} MiB with swap disabled`)
}
function rustEngine(): EngineChoice | undefined {
  const said = process.env['OFFICE_RUST_ENGINE']?.trim() ?? ''
  return said === '' ? undefined : said === 'off' ? false : said
}
kills()
const path = '/worker/work'
rmSync(path, { force: true })
process.umask(0o077)
workerService(kills, megabytesHere(), rustEngine()).listen(path)
