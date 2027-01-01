import { Effect } from 'effect'
import type { FontBook, Pages } from '@office/draw'
import type { Refusal } from '@office/core'
import type * as tasks from '../artifacts/file-tasks.ts'
import type { Registry } from '../artifacts/registry.ts'
import * as benches from '../artifacts/workbench.ts'
import type { EngineChoice } from '../deploy/rust-engine.ts'
import { fileWorkers as workersFor } from '../deploy/start-server.ts'
import { workFor as workingFor } from '../deploy/work-for.ts'
import * as pools from '../deploy/worker-pool.ts'
import { pagesToPdf as writing } from '../pictures/pages-to-pdf.ts'
import { picturePainter as painting } from '../pictures/painter.ts'
import { answerOf, atOnce, promised } from '../store/db/running.ts'

type TaskName = tasks.TaskName
type Tasks = tasks.Tasks
export interface Workshop {
  readonly run: <K extends TaskName>(
    name: K,
    takes: Tasks[K]['takes'],
    whose: readonly string[],
  ) => Promise<Tasks[K]['gives'] | Refusal>
  readonly close: () => Promise<void>
}
interface Task<K extends TaskName> {
  readonly name: K
  readonly takes: Tasks[K]['takes']
  readonly pdfPages?: true
}
export interface WorkerTasks {
  readonly carryOut: <K extends TaskName>(task: Task<K>) => Promise<Tasks[K]['gives'] | Refusal>
}
type Drawn = { readonly bytes: Uint8Array; readonly notExact: readonly string[] } | Refusal
type Still = NonNullable<tasks.Painter['still']>
type Cut = NonNullable<tasks.Painter['cut']>
export interface Painter {
  readonly fonts?: FontBook
  readonly still?: (...given: Parameters<Still>) => Promise<Drawn>
  readonly cut?: (...given: Parameters<Cut>) => Promise<Uint8Array | undefined>
  readonly picture: (pages: Pages, index: number) => Promise<Drawn>
  readonly pdf: (pages: Pages, title: string, made?: Date) => Promise<Drawn>
  readonly forChat: (
    pages: Pages,
  ) => Promise<{ readonly drawing: string; readonly notExact: readonly string[] } | Refusal>
}

export const painterFrom = ({ fonts, still, cut, picture, pdf, forChat }: Painter): tasks.Painter => ({
  ...(fonts === undefined ? {} : { fonts }),
  ...(still === undefined ? {} : { still: (...given) => answerOf(() => still(...given)) }),
  ...(cut === undefined ? {} : { cut: (...given) => answerOf(() => cut(...given)) }),
  picture: (pages, index) => answerOf(() => picture(pages, index)),
  pdf: (pages, title, made) => answerOf(() => pdf(pages, title, made)),
  forChat: (pages) => answerOf(() => forChat(pages)),
})
export const workshopFrom = (workshop: Workshop): tasks.Workshop => ({
  run: (name, takes, whose) => answerOf(() => workshop.run(name, takes, whose)),
  close: () => answerOf(() => workshop.close()),
})
const workshopOf = (its: tasks.Workshop): Workshop => ({
  run: promised(its.run),
  close: promised(its.close),
})
export const picturePainter = promised((fontFolder: URL) =>
  Effect.map(painting(fontFolder), ({ fonts, still, cut, picture, pdf, forChat }) => ({
    fonts,
    still: promised(still),
    ...(cut === undefined ? {} : { cut: promised(cut) }),
    picture: promised(picture),
    pdf: promised(pdf),
    forChat: promised(forChat),
  })),
)
export const pagesToPdf = promised(writing)

export class Workbench implements WorkerTasks {
  readonly #its: benches.Workbench
  constructor(types: Registry, painter: Painter | undefined, report: (error: unknown) => void, rest?: () => void) {
    this.#its = new benches.Workbench(types, painter === undefined ? undefined : painterFrom(painter), report, rest)
  }
  carryOut<K extends TaskName>(task: Task<K>): Promise<Tasks[K]['gives'] | Refusal> {
    return promised(() => this.#its.carryOut(task))()
  }
}
export const onTheSpot = (bench: Workbench): Workshop => ({
  run: (name, takes) => bench.carryOut({ name, takes }),
  close: () => Promise.resolve(),
})
export class WorkerPool implements Workshop {
  readonly #its: pools.WorkerPool
  constructor(options: pools.PoolOptions) {
    this.#its = new pools.WorkerPool(options)
  }
  readonly run = <K extends TaskName>(
    name: K,
    takes: Tasks[K]['takes'],
    whose: readonly string[],
  ): Promise<Tasks[K]['gives'] | Refusal> => promised(() => this.#its.run(name, takes, whose))()
  readonly close = (): Promise<void> => promised(this.#its.close)()
}
export const fileWorkers = (
  fontFolder: URL,
  report: (error: unknown) => void,
  limits?: Parameters<typeof workersFor>[2],
  rustEngine?: EngineChoice,
): Workshop => workshopOf(atOnce(workersFor(fontFolder, report, limits, rustEngine)))
export const workFor = (bench: (report: (error: unknown) => void) => Promise<WorkerTasks>): void => {
  workingFor((report) =>
    Effect.map(
      answerOf(() => bench(report)),
      (its) => ({ carryOut: (task) => answerOf(() => its.carryOut(task)) }),
    ),
  )
}
