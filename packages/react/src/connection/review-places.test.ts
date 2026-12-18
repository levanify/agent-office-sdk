import { describe, expect, it } from 'vitest'
import { choiceFor, reviewed, type Clash, type Shown } from './review-places.ts'

const typed = (value: number): NonNullable<Clash['main']> => ({ state: 'typed', value })
const shown = (value: number): Shown => ({ cell: typed(value), text: undefined })
const difference = { place: 'Model!C2', before: typed(10), after: typed(30) }
const relied: Clash = { item: 'i_1', place: 'Model!C2', why: 'The draft was made from this, and it has changed since', choices: ['draft'] }
const both: Clash = { item: 'i_2', place: 'Model!C2', why: 'Ben changed this too, in version 5', choices: ['main', 'draft'], changedBy: 'Ben', changedAt: '2026-12-19T01:00:00.000Z' }

describe('the places of a draft that need a decision', () => {
  it('M01 shows one place once, with what it was, what it is and what the draft says', () => {
    const [place, another] = reviewed([relied, both], [difference], new Map([['Model!C2', { main: shown(20), draft: undefined }]]))
    expect(another).toBeUndefined()
    expect([place?.before, place?.main, place?.draft].map((side) => side?.cell)).toEqual([typed(10), typed(20), typed(30)])
    expect(place?.why).toEqual(['Ben changed this too, in version 5'])
  })
  it('M01 keeps what each question can take, and says who changed the file', () => {
    const [place] = reviewed([relied, both], [difference], new Map())
    expect(place?.items).toEqual([{ item: 'i_1', choices: ['draft'] }, { item: 'i_2', choices: ['main', 'draft'] }])
    expect([place?.both, place?.changedBy, place?.changedAt]).toEqual([true, 'Ben', '2026-12-19T01:00:00.000Z'])
  })
  it('M01 takes the three values from the clash itself', () => {
    const [place] = reviewed([{ ...both, before: typed(1), main: typed(2), draft: typed(3) }], [], new Map())
    expect([place?.before, place?.main, place?.draft].map((side) => side?.cell)).toEqual([typed(1), typed(2), typed(3)])
  })
  it('M01 is decided only when every question about the place is', () => {
    expect(reviewed([{ ...relied, choice: 'draft' }, both], [], new Map()).map((place) => place.decided)).toEqual([false])
    expect(reviewed([{ ...relied, choice: 'draft' }, { ...both, choice: 'main' }], [], new Map()).map((place) => place.decided)).toEqual([true])
  })
  it('M01 shows what it comes to after the merge apart from the number of the draft', () => {
    const total: Clash = { item: 'i_3', place: 'Model!C2', why: 'Both sides changed what this comes to', choices: ['draft'], main: typed(20), draft: typed(30) }
    const [unknown] = reviewed([total], [difference], new Map()), [known] = reviewed([{ ...total, merged: typed(40) }], [difference], new Map())
    expect(unknown?.merged).toBeUndefined()
    expect([known?.both, known?.main?.cell, known?.draft?.cell, known?.merged?.cell]).toEqual([false, typed(20), typed(30), typed(40)])
  })
  it('E11 offers wording that keeps the change of both sides, and never takes it for a place that has no such wording', () => {
    const words: Clash = { ...both, choices: ['main', 'draft', 'both'], merged: { state: 'typed', value: 'Little changes soon.' }, choice: 'both' }, [place] = reviewed([words], [], new Map())
    expect(place).toMatchObject({ both: true, choice: 'both', merged: { cell: { value: 'Little changes soon.' } }, decided: true })
    expect([choiceFor(['main', 'draft', 'both'], 'both'), choiceFor(['main', 'draft'], 'both'), choiceFor(['draft'], 'main'), choiceFor(['main'], 'draft')]).toEqual(['both', 'draft', 'draft', 'main'])
  })
  it('T16 shows who decided a place, and where an agent could not tell', () => {
    const [byAgent] = reviewed([relied, { ...both, choice: 'draft', decidedBy: 'Claude, for Ben', decidedVia: 'agent', decidedWhy: 'It is signed' }], [], new Map())
    expect(byAgent).toMatchObject({ choice: 'draft', decided: false, decidedBy: 'Claude, for Ben', decidedByAgent: true, decidedWhy: 'It is signed', stillOpen: [relied.why] })
    const [open] = reviewed([{ ...relied, suggests: 'cannot_tell', suggestedBy: 'Claude, for Ben', suggestsWhy: 'No source' }, both], [], new Map())
    expect(open).toMatchObject({ cannotTell: true, suggestedBy: 'Claude, for Ben', suggestsWhy: 'No source', decided: false })
    expect(open?.suggests).toBeUndefined()
  })
})
