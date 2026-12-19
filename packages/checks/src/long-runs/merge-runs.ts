import type { RawEdit } from '@office/core'
import { joinedTypes } from '@office/server'
import { baseSheet, editFrom, tried } from '../../../server/src/deploy/random-pairs.ts'
import type { LongRun } from './frame.ts'
import { wholeNumbers } from './sheet-chains.ts'

const mostOfOneSide = 3
export const mergeRuns = {
  'merge-pairs': { proves: 'E09', says: 'Two sides of one workbook are merged, also the other way round, and compared with a full calculation', length: 2 * mostOfOneSide, numbers: wholeNumbers(7_919), opens: async () => {
    const type = (await joinedTypes(new URL('../../../draw/fonts/', import.meta.url))).find((t) => t.name === 'spreadsheet')
    if (type === undefined) throw new Error('There are no spreadsheets here')
    const before = baseSheet(type)
    return { play: (turns, { length }) => {
      const random = (most: number): number => turns.next() % most, counts = [1 + random(mostOfOneSide), 1 + random(mostOfOneSide)] as const, ours: RawEdit[] = [], theirs: RawEdit[] = []
      for (const step of turns.steps(length)) {
        const side = step % 2 === 0 ? ours : theirs, edit = editFrom(random)
        if (Math.floor(step / 2) >= counts[step % 2 === 0 ? 0 : 1]) continue
        side.push(edit)
        turns.say(`${step % 2 === 0 ? 'ours' : 'theirs'} ${JSON.stringify(edit)}`)
      }
      const { faults, outcome } = tried(type, { before, ours, theirs }, random)
      return { wrong: faults.length === 0 ? undefined : `${faults.slice(0, 3).join('\n  ')}\nasked: ${outcome.answers.map(({ found, choice }) => `${found.shownAt}: ${found.why} [${choice}]`).join('\n  ')}`, counts: { asked: outcome.answers.length, pairs: 1 } }
    } }
  } },
} as const satisfies Readonly<Record<string, LongRun>>
