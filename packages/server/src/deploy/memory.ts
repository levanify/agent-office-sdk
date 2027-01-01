import { existsSync, readFileSync } from 'node:fs'
import { totalmem } from 'node:os'
import { DateTime, Effect } from 'effect'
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
const memoryOfContainer = '/sys/fs/cgroup/memory.max'
const limitOfContainer = (): string | undefined =>
  existsSync(memoryOfContainer) ? readFileSync(memoryOfContainer, 'utf8').trim() : undefined
export const memoryHere = (wishes: Partial<Memory> = {}, megabytes = usualMegabytes): Memory => ({
  ...shareFor(limitOfContainer(), totalmem(), megabytes),
  now: () => dateNow().getTime(),
  used: () => process.memoryUsage.rss(),
  pause: () => Effect.sleep(50),
  others: () => Effect.sleep(1),
  ...wishes,
})
