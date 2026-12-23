import { describe, expect, it } from 'vitest'
import { refuse } from '@office/core'
import { Drafts } from './drafts.ts'

const locked = { reason: 'locked', message: 'Ben is typing here', by: undefined } as const
interface Watched {
  readonly drafts: Drafts
  readonly said: () => readonly string[]
  readonly moveTo: (revision: number) => void
}
function watched(): Watched {
  let said: readonly string[] = [],
    revision = 5,
    sent = 0
  const say = (what: string): void => {
    said = [...said, what]
  }
  const drafts: Drafts = new Drafts({
    revision: () => revision,
    hold: (place) => {
      say(`hold ${place}`)
    },
    letGo: (place) => {
      say(`let go ${place}`)
    },
    changed: () => undefined,
    send: (_edits, says, since) => {
      if (says === 'bad') return { index: 0, refusal: refuse('invalid', 'Not a number') }
      say(`${says} since ${since}`)
      return `c${++sent}`
    },
  })
  return {
    drafts,
    said: () => said,
    moveTo: (next) => {
      revision = next
    },
  }
}
const quiet = { finish: () => undefined, refused: () => undefined }

describe('the drafts of one file', () => {
  it('E03 sends with the revision of the first letter, or of the moment when it was fitted in', () => {
    const { drafts, said, moveTo } = watched(),
      one = drafts.begin({ place: 'a', was: '', ...quiet }),
      two = drafts.begin({ place: 'b', was: '', ...quiet })
    moveTo(9)
    two.fitted()
    one.typed('x')
    two.typed('y')
    one.send([], 'one')
    two.send([], 'two')
    expect(said()).toEqual(['hold a', 'hold b', 'one since 5', 'two since 9'])
  })
  it('E04 holds a place as long as one draft needs it, and lets go however the last one ends', () => {
    const { drafts, said } = watched(),
      one = drafts.begin({ place: 'a', was: '', ...quiet })
    one.typed('x')
    one.send([], 'one')
    const two = drafts.begin({ place: 'a', was: 'x', ...quiet })
    drafts.saved('c1')
    expect(said()).toEqual(['hold a', 'one since 5'])
    two.cancel()
    two.cancel()
    expect(said()).toEqual(['hold a', 'one since 5', 'let go a'])
  })
  it('R02 keeps refused words until the person has answered, and sends nothing twice', () => {
    let told = 0
    const { drafts, said } = watched(),
      one = drafts.begin({
        place: 'a',
        was: '1',
        finish: () => undefined,
        refused: () => {
          told++
        },
      })
    one.typed('12')
    expect(one.send([], 'bad')?.refusal.message).toBe('Not a number')
    expect([told, drafts.unfinished, drafts.kept]).toEqual([
      0,
      1,
      [{ place: 'a', text: '12', message: 'Not a number' }],
    ])
    one.send([], 'again')
    one.send([], 'again')
    expect([said(), drafts.unfinished]).toEqual([['hold a', 'let go a', 'again since 5'], 0])
    expect([drafts.refused('c1', locked), drafts.refused('c1', locked), told, drafts.unfinished]).toEqual([
      true,
      false,
      1,
      1,
    ])
    one.cancel()
    expect([drafts.unfinished, drafts.kept]).toEqual([0, []])
  })
  it('E04 ends a draft that has no words yet when somebody else holds the place', () => {
    let told = 0
    const { drafts } = watched()
    drafts.begin({
      place: 'a',
      was: '1',
      finish: () => undefined,
      refused: () => {
        told++
      },
    })
    drafts.heldBy('a', locked)
    expect([told, drafts.unfinished, drafts.kept]).toEqual([1, 0, []])
  })
  it('E04 tells a sent draft once that it was saved, or once that it was refused [cap:SH-83]', () => {
    let told: readonly string[] = []
    const { drafts } = watched(),
      begin = (place: string) =>
        drafts.begin({
          place,
          was: '',
          finish: () => undefined,
          refused: ({ message }) => {
            told = [...told, `${place} refused: ${message}`]
          },
          saved: () => {
            told = [...told, `${place} saved`]
          },
        })
    begin('a').send([], 'one')
    begin('b').send([], 'two')
    expect(told).toEqual([])
    expect(drafts.refused('c2', locked)).toBe(true)
    drafts.saved('c2')
    drafts.saved('c1')
    drafts.saved('c1')
    expect(drafts.refused('c1', locked)).toBe(false)
    expect(told).toEqual(['b refused: Ben is typing here', 'a saved'])
  })
})
