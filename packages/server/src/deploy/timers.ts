import { Effect } from 'effect'
import { answerOf, begun } from '../store/db/running.ts'
import { reporting, type Report } from '../store/db/trouble.ts'
import { waits } from './lifetime.ts'

const turn = (report: Report, milliseconds: number, go: () => void): Effect.Effect<unknown> =>
  Effect.andThen(
    answerOf((signal) => waits(milliseconds, signal)),
    reporting(report)(Effect.sync(go)),
  )

export const every = (report: Report, milliseconds: number, go: () => void): (() => void) =>
  begun(Effect.forever(turn(report, milliseconds, go)))
export const after = (report: Report, milliseconds: number, go: () => void): (() => void) =>
  begun(turn(report, milliseconds, go))
