import type { LongRun, Opened } from './frame.ts'

export const breaksAtThree: LongRun = {
  proves: 'M01',
  says: 'A run that fails on purpose when three large numbers came',
  length: 40,
  opens: () => ({
    play: (turns, { length }) => {
      const seen: string[] = []
      for (const step of turns.steps(length)) {
        const number = turns.next(),
          also = turns.next()
        if (number > 0.8) seen.push(`${step} ${also.toFixed(6)}`)
        if (seen.length === 3) return { wrong: `Three large numbers\n${seen.join('\n')}` }
      }
      return { wrong: undefined, counts: { large: seen.length } }
    },
  }),
}
const onlyAt = (bad: number, does: () => void) => (): Opened => ({
  play: (turns, { seed, length }) => {
    for (const _ of turns.steps(length)) turns.next()
    if (seed === bad) does()
    return { wrong: undefined }
  },
})
const onlyOnce = (bad: number): Opened => {
  let isOver = false
  return {
    play: (turns, { seed, length }) => {
      for (const _ of turns.steps(length)) turns.next()
      if (seed !== bad || isOver) return { wrong: undefined }
      isOver = true
      return { wrong: 'It was wrong this one time' }
    },
  }
}
export const plantedRuns = {
  'planted-fault': breaksAtThree,
  'planted-throw': {
    proves: 'M01',
    says: 'A run that throws at seed 2 on purpose',
    length: 2,
    opens: onlyAt(2, () => {
      throw new Error('It was thrown on purpose')
    }),
  },
  'planted-hang': {
    proves: 'M01',
    says: 'A run that never ends at seed 2 on purpose',
    length: 2,
    seconds: 3,
    opens: onlyAt(2, () => {
      for (;;);
    }),
  },
  'planted-once': {
    proves: 'M01',
    says: 'A run that fails at seed 2 on purpose, and not when it is played again',
    length: 2,
    opens: () => onlyOnce(2),
  },
} as const satisfies Readonly<Record<string, LongRun>>
