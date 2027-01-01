import { Cause, Effect } from 'effect'
import { flushCompileCache } from 'node:module'
import { parentPort } from 'node:worker_threads'
import { isRefusal, type Refusal } from '@office/core'
import type { Asked, Tasks, TaskName } from '../artifacts/workbench.ts'
import { promised } from '../store/db/running.ts'

export interface Ready {
  readonly kind: 'ready'
}
export type Told<T> = { readonly reports: readonly string[] } & (
  | { readonly kind: 'made'; readonly made: T }
  | { readonly kind: 'refused'; readonly refused: string; readonly message: string }
  | { readonly kind: 'failed' }
)
const toldOf = (error: unknown): string => (error instanceof Error ? (error.stack ?? error.message) : String(error))

interface WorkerTasks {
  readonly carryOut: <K extends TaskName>(task: {
    readonly name: K
    readonly takes: Tasks[K]['takes']
    readonly pdfPages?: true
  }) => Effect.Effect<Tasks[K]['gives'] | Refusal>
}
export function workFor(bench: (report: (error: unknown) => void) => Effect.Effect<WorkerTasks>): void {
  const port = parentPort,
    reports: string[] = [],
    report = (error: unknown): void => {
      reports.push(toldOf(error))
    }
  if (port === null) {
    void promised(() => Effect.die(new Error('This has to be started as a worker, by WorkerPool')))()
    return
  }
  const carryOut = (tasks: WorkerTasks, asked: Asked): Effect.Effect<Told<unknown>> =>
    Effect.matchCause(tasks.carryOut(asked), {
      onSuccess: (made): Told<unknown> => {
        const its = { reports: reports.splice(0) }
        return isRefusal(made)
          ? { ...its, kind: 'refused', refused: made.refused, message: made.message }
          : { ...its, kind: 'made', made }
      },
      onFailure: (cause): Told<unknown> => {
        report(Cause.squash(cause))
        return { kind: 'failed', reports: reports.splice(0) }
      },
    })
  const answer = promised((tasks: WorkerTasks, asked: Asked) =>
    Effect.map(carryOut(tasks, asked), (told) => {
      port.postMessage(told)
    }),
  )
  void promised(() =>
    Effect.map(bench(report), (tasks) => {
      const its: Ready = { kind: 'ready' }
      port.on('message', (asked: Asked) => {
        void answer(tasks, asked)
      })
      port.postMessage(its)
      flushCompileCache()
    }),
  )()
}
