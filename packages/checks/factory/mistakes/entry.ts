import { Schema } from 'effect'
import { taking } from '@office/core'
import { seriousKinds } from '../reports/form.ts'
import { kinds } from './kinds.data.ts'

const Words = Schema.Trim.check(Schema.isMinLength(10), Schema.isMaxLength(1_000)),
  Path = Schema.String.check(
    Schema.isPattern(/^(packages|app|plugin)\/[\w./-]+$/),
    Schema.makeFilter((path) => !path.split('/').includes('..'), { message: 'A path inside the repository' }),
  )
export const levels = ['layout', 'types', 'lint', 'test', 'written rule'] as const
const Prevention = Schema.Union([
  taking({
    by: Schema.Literals(['layout', 'types', 'lint']),
    how: Words,
    oldMistake: taking({ file: Path, code: Schema.String.check(Schema.isMinLength(10), Schema.isMaxLength(4_000)) }),
  }),
  taking({ notPossible: Words }),
])
export const Entry = taking({
  mistake: Words,
  kind: Schema.String.check(Schema.isPattern(/^[a-z][a-z-]{3,40}$/)),
  startedIn: Path,
  couldHaveStopped: Schema.Literals(levels),
  serious: Schema.NullOr(Schema.Literals(seriousKinds)),
  case: taking({
    file: Path,
    name: Schema.String.check(Schema.isMinLength(5)),
    failedWith: Schema.String.check(Schema.isMinLength(12)),
  }),
  prevention: Schema.NullOr(Prevention),
  commit: Schema.optional(Schema.String.check(Schema.isPattern(/^[0-9a-f]{7,40}$/))),
})
export type Entry = typeof Entry.Type

export const isKnownKind = (kind: string): boolean => Object.hasOwn(kinds, kind)
export type Owes = 'nothing more' | 'prevention'
export const owes = (entry: Entry, reportIsSerious: boolean, earlier: readonly Entry[]): Owes =>
  entry.serious !== null || reportIsSerious || earlier.some((other) => other.kind === entry.kind)
    ? 'prevention'
    : 'nothing more'
