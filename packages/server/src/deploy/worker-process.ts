import { existsSync, readFileSync } from 'node:fs'
import { Worker } from 'node:worker_threads'
import { untilWeEnd } from './lifetime.ts'
import { setupIn, taskIn, wrongMessage } from './worker-messages.ts'

const statusOfLinux = '/proc/self/status'
function peakWithoutParent(): number | undefined {
  if (!existsSync(statusOfLinux)) return undefined
  const kilobytes = /^VmHWM:\s+(\d+) kB$/m.exec(readFileSync(statusOfLinux, 'utf8'))?.[1]
  return kilobytes === undefined ? undefined : Number(kilobytes) * 1024
}
function start(input: unknown): void {
  const setup = setupIn(input)
  if (setup === undefined) throw new Error(wrongMessage)
  const { megabytes, entry, gives } = setup
  const ceiling = megabytes * 1024 * 1024
  const check = (): void => {
    const peak = peakWithoutParent() ?? process.resourceUsage().maxRSS * 1024
    if (Math.max(peak, process.memoryUsage.rss()) > ceiling) process.exit(78)
  }
  untilWeEnd(5, check)
  const worker = new Worker(new URL(entry), { workerData: gives })
  process.on('message', (request: unknown) => {
    check()
    const task = taskIn(request)
    if (task === undefined) throw new Error(wrongMessage)
    worker.postMessage(task)
  })
  worker.on('message', (reply: unknown) => {
    check()
    if (process.send === undefined || typeof reply !== 'object' || reply === null)
      throw new Error('Broken worker channel')
    process.send(reply)
  })
  worker.once('error', (error: unknown) => {
    if (error instanceof Error && 'code' in error && error.code === 'ERR_WORKER_OUT_OF_MEMORY') process.exit(78)
    throw error
  })
  worker.once('exit', () => {
    process.exit(1)
  })
}
process.once('disconnect', () => {
  process.exit(0)
})
process.once('message', start)
