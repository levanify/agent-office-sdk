import { readFileSync } from 'node:fs'
import { totalmem } from 'node:os'
import { after } from './lifetime.ts'
import { shareOfOneOrganisation, whileOpening, type Memory } from '../artifacts/open-files.ts'

const ofLimit = { budget: 0.35, ceiling: 0.9 } as const,
  ofComputer = { budget: 0.23, ceiling: 0.6 } as const,
  atRest = 250e6,
  writtenByWorker = 850e6
type Share = Pick<Memory, 'budget' | 'ceiling' | 'largest' | 'server' | 'neededFor'>
export function shareFor(limit: string | undefined, computer: number): Share {
  const bytes = Number(limit),
    isLimited = Number.isSafeInteger(bytes) && bytes > 0 && bytes < computer,
    [all, part] = isLimited ? [bytes, ofLimit] : [computer, ofComputer],
    ceiling = all * part.ceiling,
    budget = all * part.budget
  return {
    budget,
    ceiling,
    largest: Math.min((ceiling - atRest) / whileOpening, budget * shareOfOneOrganisation, writtenByWorker),
    server: all,
    neededFor: (weight) =>
      weight > writtenByWorker
        ? undefined
        : Math.max(weight / shareOfOneOrganisation / part.budget, (weight * whileOpening + atRest) / part.ceiling),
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
export const memoryHere = (wishes: Partial<Memory> = {}): Memory => ({
  ...shareFor(limitOfContainer(), totalmem()),
  now: () => Date.now(),
  used: () => process.memoryUsage.rss(),
  pause: () => new Promise((go) => after(50, go)),
  ...wishes,
})
