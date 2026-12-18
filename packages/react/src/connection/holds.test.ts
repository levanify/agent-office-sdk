import { describe, expect, it } from 'vitest'
import type { FromBrowser, NotTaken } from '@office/core'
import { Holds } from './holds.ts'

const byBen: NotTaken = { reason: 'locked', message: 'Ben is typing', by: { id: 'u_ben', name: 'Ben', colour: '#000000', connection: 'n_ben' } }
const turnOf = (message: FromBrowser | undefined): number => { if (message?.kind !== 'hold') throw new Error('Nothing was asked'); return message.turn }

describe('the lock on a place where somebody types', () => {
  const ready = (): { readonly holds: Holds; readonly sent: readonly FromBrowser[]; readonly taken: readonly string[] } => {
    const sent: FromBrowser[] = [], taken: string[] = []
    return { holds: new Holds({ send: (message) => { sent.push(message) }, online: () => true, taken: (place) => { taken.push(place) } }), sent, taken }
  }

  it('K27 waits for its own lock, and takes nothing from the answer to an attempt that ended', () => {
    const { holds, sent, taken } = ready()
    holds.hold('A1')
    const before = turnOf(sent.at(-1))
    holds.letGo('A1')
    holds.hold('A1')
    const now = turnOf(sent.at(-1))
    expect(now).not.toBe(before)
    holds.granted(before)
    expect(holds.refused(before, byBen)).toBe(true)
    expect([holds.unanswered, taken]).toEqual([true, []])
    holds.refused(now, byBen)
    expect([holds.unanswered, taken]).toEqual([false, ['A1']])
  })
  it('K27 lets go of each place by itself, and asks for the others again when the line is back', () => {
    const { holds, sent } = ready()
    holds.hold('A1')
    holds.hold('B1')
    holds.letGo('A1')
    holds.letGo('A1')
    holds.lineLost()
    holds.lineBack()
    expect(sent.map((m) => (m.kind === 'hold' ? `hold ${m.place}` : m.kind))).toEqual(['hold A1', 'hold B1', 'release', 'hold B1'])
  })
})
