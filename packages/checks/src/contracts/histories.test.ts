import { Schema } from 'effect'
import { beforeAll, describe, expect, it } from 'vitest'
import { Histories, historiesNow, historyProblems } from './histories.ts'

describe('what people recorded with one release, opened with the next', () => {
  let saved: Histories
  beforeAll(() => {
    saved = Schema.decodeUnknownSync(Histories)(JSON.parse(JSON.stringify(historiesNow())))
  }, 600_000)
  it('C09 repeats and takes back every recorded edit of every kind of file, and the file shows the same as then', () => {
    expect(saved.spreadsheet.steps.length + saved.deck.steps.length + saved.document.steps.length).toBeGreaterThan(150)
    expect(historyProblems(saved)).toEqual([])
  }, 600_000)
  it('C09 notices a recorded edit that gives something else, or cannot be read', () => {
    const [first, second, ...others] = saved.document.steps
    if (first === undefined || second === undefined) throw new Error('Nothing was recorded')
    const problems = historyProblems({
      ...saved,
      document: {
        ...saved.document,
        steps: [{ ...first, shows: 'something else' }, { ...second, recorded: { edits: 'lost' } }, ...others],
      },
    })
    expect(problems).toHaveLength(2)
    expect(problems.join('\n')).toMatch(/gives another file now[\s\S]*cannot be repeated/)
  }, 600_000)
})
