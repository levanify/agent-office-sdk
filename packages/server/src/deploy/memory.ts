import { readFileSync } from 'node:fs'
import { totalmem } from 'node:os'
import { DateTime, Effect } from 'effect'
import { after } from './lifetime.ts'
import { megabytesFor, usualMegabytes, writtenWith } from './worker-memory.ts'
import { shareOfOneOrganisation, whileOpening, worstPeak, type Memory } from '../artifacts/open-files.ts'

export const dateNow = (): Date => DateTime.toDateUtc(DateTime.nowUnsafe())
const ofLimit = { budget: 0.35, ceiling: 0.9 } as const,
  ofComputer = { budget: 0.23, ceiling: 0.6 } as const,
  atRest = 250e6,
  grown = 1.2
type Share = Pick<Memory, 'budget' | 'ceiling' | 'largest' | 'server' | 'neededFor'>
export function shareFor(limit: string | undefined, computer: number, megabytes = usualMegabytes): Share {
  const bytes = Number(limit),
    isLimited = Number.isSafeInteger(bytes) && bytes > 0 && bytes < computer,
    [all, part] = isLimited ? [bytes, ofLimit] : [computer, ofComputer],
    ceiling = all * part.ceiling,
    budget = all * part.budget,
    beside = part.ceiling - part.budget * grown,
    written = writtenWith(megabytes)
  return {
    budget,
    ceiling,
    largest: Math.min(
      (ceiling - atRest) / whileOpening,
      (all * beside - atRest) / worstPeak,
      budget * shareOfOneOrganisation,
      written,
    ),
    server: all,
    neededFor: (weight) => ({
      server: Math.max(
        weight / shareOfOneOrganisation / part.budget,
        (weight * whileOpening + atRest) / part.ceiling,
        (weight * worstPeak + atRest) / beside,
      ),
      workers: weight > written ? megabytesFor(weight) : undefined,
    }),
  }
}
const isMissing = (error: unknown): boolean =>
  typeof error === 'object' && error !== null && 'code' in error && error.code === 'ENOENT'
function limitOfContainer(): string | undefined {
  try {
    return readFileSync('/sys/fs/cgroup/memory.max', 'utf8').trim()
  } catch (error) {
    if (isMissing(error)) return undefined
    throw error
  }
}
const othersFirst = Effect.callback<void>((resume) => {
  after(0, () => {
    resume(Effect.void)
  })
})
export const memoryHere = (wishes: Partial<Memory> = {}, megabytes = usualMegabytes): Memory => ({
  ...shareFor(limitOfContainer(), totalmem(), megabytes),
  now: () => dateNow().getTime(),
  used: () => process.memoryUsage.rss(),
  pause: () => Effect.sleep(50),
  others: () => othersFirst,
  ...wishes,
})
