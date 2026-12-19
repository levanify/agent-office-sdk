import type { LongRun } from './frame.ts'

export const breaksAtThree: LongRun = {
  proves: 'M01', says: 'A run that fails on purpose when three large numbers came', length: 40,
  opens: () => ({ play: (turns, { length }) => {
    const seen: string[] = []
    for (const step of turns.steps(length)) {
      const number = turns.next(), also = turns.next()
      if (number > 0.8) seen.push(`${step} ${also.toFixed(6)}`)
      if (seen.length === 3) return { wrong: `Three large numbers\n${seen.join('\n')}` }
    }
    return { wrong: undefined, counts: { large: seen.length } }
  } }),
}
