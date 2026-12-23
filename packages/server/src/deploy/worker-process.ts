import { existsSync, readFileSync } from 'node:fs'
import { Worker } from 'node:worker_threads'
import { z } from 'zod'
import { every } from './lifetime.ts'

const setup = z.strictObject({
  entry: z.url({ protocol: /^file$/ }),
  gives: z.unknown().optional(),
  megabytes: z.number().positive().finite(),
})
const task = z.strictObject({
  name: z.string().min(1),
  takes: z.unknown(),
  boardFrames: z.literal(true).optional(),
  contactTables: z.literal(true).optional(),
  scalarFields: z.literal(true).optional(),
  pdfPages: z.literal(true).optional(),
  recordOutlines: z.literal(true).optional(),
})

const statusOfLinux = '/proc/self/status'
function peakWithoutParent(): number | undefined {
  if (!existsSync(statusOfLinux)) return undefined
  const kilobytes = /^VmHWM:\s+(\d+) kB$/m.exec(readFileSync(statusOfLinux, 'utf8'))?.[1]
  return kilobytes === undefined ? undefined : Number(kilobytes) * 1024
}
function start(input: unknown): void {
  const { megabytes, entry, gives } = setup.parse(input)
  const ceiling = megabytes * 1024 * 1024
  const check = (): void => {
    const peak = peakWithoutParent() ?? process.resourceUsage().maxRSS * 1024
    if (Math.max(peak, process.memoryUsage.rss()) > ceiling) process.exit(78)
  }
  check()
  const stop = every(5, check)
  const worker = new Worker(new URL(entry), { workerData: gives })
  process.on('message', (request: unknown) => {
    check()
    worker.postMessage(task.parse(request))
  })
  worker.on('message', (reply: unknown) => {
    check()
    if (process.send === undefined || typeof reply !== 'object' || reply === null)
      throw new Error('Broken worker channel')
    process.send(reply)
  })
  worker.once('exit', () => {
    stop()
    process.exit(1)
  })
}
process.once('disconnect', () => {
  process.exit(0)
})
process.once('message', start)
