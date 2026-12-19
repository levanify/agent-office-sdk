import { describe, expect, it } from 'vitest'
import { viewing, type Look, type Viewing, type ViewingEvent } from './viewing.ts'

const look = (revision: number, more: Partial<Look> = {}): Look => ({
  title: 'Budget', type: 'spreadsheet', revision, seen: `s${revision}`, mayEdit: true, old: [],
  part: { place: 'Sheet1!A1:B2', name: 'Sheet1', width: 10, height: 10, picture: '', about: 'B2', spots: [], turns: { number: 1, of: 1 }, further: {}, notExact: [], grid: { sheet: 'Sheet1', date1904: false, rows: [{ name: '1', at: 0, size: 5 }, { name: '2', at: 5, size: 5 }], columns: [{ name: 'A', at: 0, size: 5 }, { name: 'B', at: 5, size: 5 }], cells: [] } }, ...more,
})
const after = (...events: readonly ViewingEvent[]): Viewing => events.reduce((state, event) => viewing.step(state, event), viewing.start(undefined)), begins: ViewingEvent = { kind: 'begin', spot: 'A1', text: '7', before: '' }

describe('everything the view inside a chat can be doing', () => {
  it('T23 begins at the place that the answer is about, and leaves the choice of the person alone afterwards', () => {
    expect(after({ kind: 'shown', look: look(1) }).chosen).toBe('B2')
    expect(after({ kind: 'shown', look: look(1) }, { kind: 'choose', spot: 'A2' }, { kind: 'shown', look: look(2) }).chosen).toBe('A2')
  })
  it('T20 keeps what is being typed when the file changes, with the version it began from', () => {
    const state = after({ kind: 'shown', look: look(1) }, begins, { kind: 'type', text: '75' }, { kind: 'shown', look: look(2) })
    expect(state.field).toMatchObject({ spot: 'A1', text: '75', look: { revision: 1 } })
    expect(after({ kind: 'shown', look: look(1) }, begins, { kind: 'choose', spot: 'B1' }).chosen).toBe('A1')
  })
  it('T20 lets nobody type who may not edit, also when that changes while they type', () => {
    expect(after({ kind: 'shown', look: look(1, { mayEdit: false }) }, begins).field).toBeUndefined()
    expect(after({ kind: 'shown', look: look(1) }, begins, { kind: 'shown', look: look(1, { mayEdit: false }) }).field).toBeUndefined()
  })
  it('T21 forgets everything it knew when access ends', () => {
    expect(after({ kind: 'shown', look: look(1) }, begins, { kind: 'said', says: 'Gone', mayTry: false })).toEqual({ ...viewing.start(undefined), stage: { kind: 'said', says: 'Gone', mayTry: false } })
  })
  it('T20 has every sent text in one place until it is settled', () => {
    const sent = after({ kind: 'shown', look: look(1) }, begins, { kind: 'send', number: 1 }), asked = viewing.step(sent, { kind: 'asks', number: 1, question: { kind: 'changed', now: '9' } })
    expect([sent.field, sent.waiting.length]).toEqual([undefined, 1])
    expect(viewing.step(sent, begins).field).toBeUndefined()
    expect(viewing.step(asked, { kind: 'again', number: 1, look: look(2), before: '9' }).waiting).toMatchObject([{ before: '9', asks: undefined, look: { revision: 2 } }])
    expect(viewing.step(asked, { kind: 'settled', number: 1, change: 'c_1' })).toMatchObject({ waiting: [], done: ['c_1'] })
  })
})
