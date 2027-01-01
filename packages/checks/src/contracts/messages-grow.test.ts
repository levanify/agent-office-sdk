import { Option, Result } from 'effect'
import { readAs, FromBrowser, FromServer } from '@office/core'
import { describe, expect, it } from 'vitest'

const person = { id: 'u_1', name: 'Ann', colour: '#112233', connection: 'c1', later: 1 }
const step = { edit: 'setCells', version: 1, recorded: {}, later: 1 }
const change = {
  id: 'h_1',
  revision: 3,
  changeId: 'g1-1',
  by: 'u_1',
  byName: 'Ann',
  via: 'web',
  session: 's',
  at: '2026-12-19',
  requestId: 'q_1',
  undoes: [],
  says: '',
  later: 1,
  recorded: { edits: [step], undo: [step], touched: [], moved: 0, later: 1 },
}
const messages = [
  {
    kind: 'welcome',
    connection: 'c1',
    revision: 3,
    role: 'editor',
    title: 'T',
    generation: 'g1',
    people: [person],
    missed: [change],
    reload: false,
  },
  { kind: 'changed', change, yours: 1 },
  { kind: 'refused', turn: 1, refused: 'locked', message: 'No' },
  { kind: 'held', turn: 1 },
  { kind: 'holding', place: 'p', by: person },
  { kind: 'people', people: [person] },
  { kind: 'watching' },
  { kind: 'now', revision: 3 },
  { kind: 'files', workspaces: ['w_1'] },
  { kind: 'closed', why: 'moved' },
] as const

describe('a page that stayed open while the server was updated', () => {
  it.each(messages)('C07 still understands "$kind" when the new server says more than it knows', (message) => {
    expect(Result.getFailure(readAs(FromServer, { ...message, later: { more: true } }))).toEqual(Option.none())
  })
  it('C07 is told when it sends something that the server does not know', () => {
    expect(
      Result.isSuccess(
        readAs(FromBrowser, { kind: 'change', turn: 1, baseRevision: 1, changeId: 'g1-1', edits: [step] }),
      ),
    ).toBe(false)
    expect(Result.isSuccess(readAs(FromBrowser, { kind: 'release', turn: 1, later: 1 }))).toBe(false)
  })
})
