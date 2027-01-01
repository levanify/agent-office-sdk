import { parentPort, workerData } from 'node:worker_threads'

export const workerEntry = (): URL => new URL('./bounded-worker.ts', import.meta.url)

function settingsIn(value: unknown): { readonly atStartup: boolean } {
  if (typeof value === 'object' && value !== null && 'atStartup' in value && typeof value.atStartup === 'boolean')
    return { atStartup: value.atStartup }
  throw new Error('This worker has to know when it takes its memory')
}
function paperIn(value: unknown): { readonly name: string; readonly bytes: Uint8Array } {
  const takes = typeof value === 'object' && value !== null && 'takes' in value ? value.takes : undefined
  if (typeof takes === 'object' && takes !== null && 'name' in takes && 'bytes' in takes) {
    const { name, bytes } = takes
    if (typeof name === 'string' && bytes instanceof Uint8Array) return { name, bytes }
  }
  throw new Error('This worker counts the pages of named bytes')
}
function exercise(): void {
  const port = parentPort
  if (port === null) return
  const { atStartup } = settingsIn(workerData)
  const allocate = (megabytes = 96): Uint8Array => new Uint8Array(megabytes * 1024 * 1024).fill(7)
  const kept: Uint8Array[] = []
  const startup = atStartup ? allocate() : undefined
  port.on('message', (input: unknown) => {
    const takes = paperIn(input)
    if (takes.name === 'keeps') kept.push(allocate(80))
    const large = takes.name === 'large' ? allocate() : startup
    const value = process.env['OFFICE_PRIVATE_PROBE'] === undefined && takes.bytes[0] === 42 ? process.pid : -1
    port.postMessage({ kind: 'made', made: large?.at(-1) ?? value, reports: [] })
  })
  port.postMessage({ kind: 'ready' })
}
exercise()
