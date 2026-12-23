import { parentPort, workerData } from 'node:worker_threads'
import { z } from 'zod'

export const workerEntry = (): URL => new URL('./bounded-worker.ts', import.meta.url)

function exercise(): void {
  const port = parentPort
  if (port === null) return
  const settings = z.object({ atStartup: z.boolean() }).parse(workerData)
  const allocate = (megabytes = 96): Uint8Array => new Uint8Array(megabytes * 1024 * 1024).fill(7)
  const kept: Uint8Array[] = []
  const startup = settings.atStartup ? allocate() : undefined
  port.on('message', (input: unknown) => {
    const { takes } = z.object({ takes: z.object({ name: z.string(), bytes: z.instanceof(Uint8Array) }) }).parse(input)
    if (takes.name === 'keeps') kept.push(allocate(80))
    const large = takes.name === 'large' ? allocate() : startup
    const value = process.env['OFFICE_PRIVATE_PROBE'] === undefined && takes.bytes[0] === 42 ? process.pid : -1
    port.postMessage({ kind: 'made', made: large?.at(-1) ?? value, reports: [] })
  })
  port.postMessage({ kind: 'ready' })
}
exercise()
