import { describe, expect, it } from 'vitest'
import { reviewed, type Clash, type Shown } from './review-places.ts'

const typed = (value: number): NonNullable<Clash['main']> => ({ state: 'typed', value })
const shown = (value: number): Shown => ({ cell: typed(value), text: undefined })
const difference = { place: 'Model!C2', before: typed(10), after: typed(30) }
const relied: Clash = { item: 'i_1', place: 'Model!C2', why: 'The draft was made from this, and it has changed since' }
const both: Clash = { item: 'i_2', place: 'Model!C2', why: 'Ben changed this too, in version 5' }

describe('the places of a draft that need a decision', () => {
  it('M01 shows one place once, with what it was, what it is and what the draft says', () => {
    const [place, another] = reviewed([relied, both], [difference], new Map([['Model!C2', shown(20)]]))
    expect(another).toBeUndefined()
    expect([place?.before, place?.main, place?.draft].map((side) => side?.cell)).toEqual([typed(10), typed(20), typed(30)])
    expect(place?.why).toEqual(['Ben changed this too, in version 5'])
  })
  it('M01 offers the number of the file only for the question that can take it', () => {
    const [place] = reviewed([relied, both], [difference], new Map())
    expect(place?.items).toEqual([{ item: 'i_1', both: false }, { item: 'i_2', both: true }])
  })
  it('M01 follows the choices that the server lists, whatever its words are', () => {
    const [place] = reviewed([{ ...relied, choices: ['main', 'draft'] }, { ...both, choices: ['draft'] }], [difference], new Map())
    expect(place?.items.map((item) => item.both)).toEqual([true, false])
  })
  it('M01 is decided only when every question about the place is', () => {
    expect(reviewed([{ ...relied, choice: 'draft' }, both], [], new Map()).map((place) => place.decided)).toEqual([false])
    expect(reviewed([{ ...relied, choice: 'draft' }, { ...both, choice: 'main' }], [], new Map()).map((place) => place.decided)).toEqual([true])
  })
  it('M01 never shows the number of the draft as the number after the merge', () => {
    const total: Clash = { item: 'i_3', place: 'Model!C2', why: 'Both sides changed what this comes to. This is what it would be after the merge' }
    const [unknown] = reviewed([total], [difference], new Map()), [known] = reviewed([{ ...total, draft: typed(40) }], [difference], new Map())
    expect(unknown?.merged).toBeUndefined()
    expect(unknown?.why.join(' ')).not.toContain('This is what it would be')
    expect(known?.merged?.cell).toEqual(typed(40))
    expect(known?.draft?.cell).toEqual(typed(30))
  })
})
