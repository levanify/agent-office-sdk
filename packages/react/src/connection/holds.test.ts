import { describe, expect, it } from 'vitest'
import type { FromBrowser, PersonHere } from '@office/core'
import { Holds } from './holds.ts'

const ben: PersonHere = { id: 'u_ben', name: 'Ben', colour: '#000000', connection: 'n_ben' }
const turnOf = (message: FromBrowser | undefined): number => { if (message?.kind !== 'hold') throw new Error('Nothing was asked'); return message.turn }

describe('the lock on a place where somebody types', () => {
  const ready = (): { readonly holds: Holds; readonly sent: FromBrowser[]; readonly told: string[] } => { const sent: FromBrowser[] = [], told: string[] = []; return { holds: new Holds((message) => { sent.push(message) }, () => true, (message) => { told.push(message) }), sent, told } }

  it('K27 waits for its own lock, and takes nothing from the answer to an attempt that ended', async () => {
    const { holds, sent, told } = ready(), first = holds.hold('A1'), before = turnOf(sent.at(-1))
    holds.release()
    expect(await first).toBeUndefined()
    let heard: string | undefined
    const second = holds.hold('A1').then((by) => { heard = by?.name ?? 'free' }), now = turnOf(sent.at(-1))
    expect(now).not.toBe(before)
    holds.granted(before)
    expect(holds.refused(before, ben, 'Ben is typing')).toBe(true)
    await Promise.resolve()
    expect([heard, holds.unanswered, told]).toEqual([undefined, true, []])
    holds.refused(now, ben, 'Ben is typing')
    await second
    expect([heard, holds.unanswered]).toEqual(['Ben', false])
  })
  it('K27 lets go of the place before it asks for another one', () => {
    const { holds, sent } = ready()
    void holds.hold('A1')
    holds.granted(turnOf(sent.at(-1)))
    void holds.hold('B1')
    expect(sent.map((m) => (m.kind === 'hold' ? `hold ${m.place}` : m.kind))).toEqual(['hold A1', 'release', 'hold B1'])
  })
})
