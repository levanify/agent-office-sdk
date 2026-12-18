import { parentPort } from 'node:worker_threads'
import { isRefusal } from '@office/core'
import type { Asked, Workbench } from '../artifacts/workbench.ts'

export interface Ready { readonly kind: 'ready' }
export type Told<T> = { readonly reports: readonly string[] } & ({ readonly kind: 'made'; readonly made: T } | { readonly kind: 'refused'; readonly refused: string; readonly message: string } | { readonly kind: 'failed' })
const toldOf = (error: unknown): string => (error instanceof Error ? error.stack ?? error.message : String(error))

export function workFor(bench: (report: (error: unknown) => void) => Promise<Workbench>): void {
  const port = parentPort, reports: string[] = [], report = (error: unknown): void => { reports.push(toldOf(error)) }, ready = bench(report)
  if (port === null) throw new Error('This has to be started as a worker, by WorkerPool')
  const carryOut = async (asked: Asked): Promise<Told<unknown>> => {
    try {
      const made = await (await ready).carryOut(asked), its = { reports: reports.splice(0) }
      return isRefusal(made) ? { ...its, kind: 'refused', refused: made.refused, message: made.message } : { ...its, kind: 'made', made }
    } catch (error) { report(error); return { kind: 'failed', reports: reports.splice(0) } }
  }
  void ready.then(() => { const its: Ready = { kind: 'ready' }; port.postMessage(its) })
  port.on('message', (asked: Asked) => { void carryOut(asked).then((told) => { port.postMessage(told) }) })
}
