import { readFileSync } from 'node:fs'
import { totalmem } from 'node:os'
import { after } from './lifetime.ts'
import { whileOpening, type Memory } from '../artifacts/open-files.ts'

const ofLimit = { budget: 0.65, ceiling: 0.9 },
  ofComputer = { budget: 0.4, ceiling: 0.6 },
  atRest = 250e6
export function shareFor(limit: string | undefined, computer: number): Pick<Memory, 'budget' | 'ceiling' | 'largest'> {
  const bytes = Number(limit),
    isLimited = Number.isSafeInteger(bytes) && bytes > 0 && bytes < computer,
    [all, part] = isLimited ? [bytes, ofLimit] : [computer, ofComputer],
    ceiling = all * part.ceiling
  return { budget: all * part.budget, ceiling, largest: (ceiling - atRest) / whileOpening }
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
  used: () => process.memoryUsage.rss(),
  pause: () => new Promise((go) => after(50, go)),
  ...wishes,
})
