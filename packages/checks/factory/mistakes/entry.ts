import { z } from 'zod'
import { seriousKinds } from '../reports/form.ts'
import { kinds } from './kinds.data.ts'

const Words = z.string().trim().min(10).max(1_000), Path = z.string().regex(/^(packages|app|plugin)\/[\w./-]+$/).refine((path) => !path.split('/').includes('..'), 'A path inside the repository')
export const levels = ['layout', 'types', 'lint', 'test', 'written rule'] as const
const Prevention = z.union([
  z.strictObject({ by: z.enum(['layout', 'types', 'lint']), how: Words, oldMistake: z.strictObject({ file: Path, code: z.string().min(10).max(4_000) }).readonly() }).readonly(),
  z.strictObject({ notPossible: Words }).readonly(),
])
export const Entry = z.strictObject({
  mistake: Words, kind: z.string().regex(/^[a-z][a-z-]{3,40}$/), startedIn: Path, couldHaveStopped: z.enum(levels), serious: z.enum(seriousKinds).nullable(),
  case: z.strictObject({ file: Path, name: z.string().min(5), failedWith: z.string().min(12) }).readonly(),
  prevention: Prevention.nullable(), commit: z.string().regex(/^[0-9a-f]{7,40}$/).optional(),
}).readonly()
export type Entry = z.infer<typeof Entry>

export const isKnownKind = (kind: string): boolean => Object.hasOwn(kinds, kind)
export type Owes = 'nothing more' | 'prevention'
export const owes = (entry: Entry, reportIsSerious: boolean, earlier: readonly Entry[]): Owes => (entry.serious !== null || reportIsSerious || earlier.some((other) => other.kind === entry.kind) ? 'prevention' : 'nothing more')
