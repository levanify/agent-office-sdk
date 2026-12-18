import { describe, expect, it } from 'vitest'
import type { PastChange } from '../connection/papers.ts'
import { decisionsIn, grouped, wordsOf } from './history-groups.ts'

const change = (revision: number, by: string, via: string, minute: number, request: string, says = `change ${revision}`): PastChange => ({ id: `h_${revision}`, revision, by, via, request, says, at: new Date(Date.UTC(2026, 11, 19, 9, minute)).toISOString() })

describe('the history as a person reads it', () => {
  it('H01 puts together what one person typed within ten minutes, and keeps what an agent did for one request together', () => {
    const groups = grouped([change(7, 'Ana', 'agent', 50, 'q_2'), change(6, 'Ana', 'agent', 20, 'q_2'), change(5, 'Ana', 'agent', 19, 'q_1'), change(4, 'Ben', 'web', 18, 'q_8'), change(3, 'Ana', 'web', 16, 'q_7'), change(2, 'Ana', 'web', 12, 'q_6'), change(1, 'Ana', 'web', 0, 'q_5')])
    expect(groups.map((g) => [g.from, g.to, g.by, g.request])).toEqual([[5, 7, 'Ana', 'q_2'], [4, 5, 'Ana', 'q_1'], [3, 4, 'Ben', undefined], [1, 3, 'Ana', undefined], [0, 1, 'Ana', undefined]])
  })
  it('H01 never joins changes with a gap between them, so that a comparison holds nobody else\'s work', () => {
    expect(grouped([change(9, 'Ana', 'web', 2, 'q_1'), change(7, 'Ana', 'web', 1, 'q_1')]).map((g) => [g.from, g.to])).toEqual([[8, 9], [6, 7]])
  })
  it('H01 says in words what an edit did, and calls an undo that was undone "put back"', () => {
    expect(['setCells Sheet1!A1, Sheet1!B2; insertRows 2 times; setName Growth', 'rename Plan', 'Type in C4', 'Took back: setCells Sheet1!A1', 'Took back: Took back: Type in C4', ''].map(wordsOf)).toEqual(['Set cells Sheet1!A1, Sheet1!B2; insert rows 2 times; set name Growth', 'Rename Plan', 'Type in C4', 'Took back: Set cells Sheet1!A1', 'Put back: Type in C4', 'Changed this file'])
  })
  it('T16 says who chose what in a merge, why and who handed it over, and counts what was only looked at', () => {
    const agent = { by: 'Claude, for Ben', via: 'agent', why: 'It is signed', handedOverBy: 'Ada' }, ben = { by: 'Ben', via: 'web' }, both = ['main', 'draft'], one = ['draft']
    expect(decisionsIn([{ ...agent, place: 'A!B6', choice: 'draft', choices: both }, { ...ben, place: 'A!B7', choice: 'main', choices: both }, { ...ben, place: 'A!B7', choice: 'draft', choices: one }, { ...agent, place: 'A!C1', choice: 'draft', choices: one }, { ...agent, place: 'A!C2', choice: 'draft', choices: one }, { ...ben, place: 'A!C3', choice: 'draft', choices: one }])).toEqual([
      'A!B6: Claude, for Ben took the draft, because: It is signed. Handed over by Ada', 'A!B7: Ben kept what was in the file', 'Claude, for Ben looked at 2 more places and went on. Handed over by Ada', 'Ben looked at A!C3 and went on',
    ])
  })
})
