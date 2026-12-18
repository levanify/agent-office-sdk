import { isRefusal } from '@office/core'
import { readDeck, saveSnapshot, valueAt, type DeckReader } from '@office/deck'
import { checkPackage, OfficePackage } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { asFile, filled, TryDeck, type Asked } from './try-deck.ts'

const start = filled().save(), one = { number: 48.2, shown: '48.2', mark: 'q/r_1|one' }, two = { number: 70, shown: '70.0', mark: 'q/r_1|two' }, linked = { artifact: 'a_1', address: 'Model!C12' }
const words = [{ text: 'Revenue of ' }, { linked, style: { bold: true } }, { text: ' and margin of ' }, { linked }, { text: ' in 2026' }]
const wordsAt = (deck: DeckReader, at: string): string => valueAt(deck, at)?.shown.flat().join('\n') ?? ''
const said = (text: string): string => `Revenue of ${text} and margin of ${text} in 2026`
describe('words with linked numbers in them', () => {
  it('L01 takes linked numbers inside the text wherever an edit takes text, and the numbers follow their cells', () => {
    const places: readonly (readonly [Asked, string, string, string])[] = [
      [{ edit: 'setText', at: 'Slide 1/Title 1', text: words }, 'Slide 1/Title 1', said('48.2'), said('70.0')],
      [{ edit: 'setText', at: 'Slide 1/Title 1', text: words, part: { find: '12%' } }, 'Slide 1/Title 1', said('48.2'), said('70.0')],
      [{ edit: 'setText', at: 'Slide 2/Table 2/B2', text: words }, 'Slide 2/Table 2/B2', said('48.2'), said('70.0')],
      [{ edit: 'addShape', slide: 'Slide 1', kind: 'text', position: { x: 10, y: 10, width: 300, height: 40 }, text: words, name: 'Box' }, 'Slide 1/Box', said('48.2'), said('70.0')],
      [{ edit: 'addSlide', layout: 'Title and Content', title: words, texts: [[{ text: 'First\n\t' }, ...words]] }, 'Slide 4/Title 1', said('48.2'), said('70.0')],
      [{ edit: 'addSlide', layout: 'Title and Content', texts: [[{ text: 'First\n\t' }, ...words]] }, 'Slide 4/Content Placeholder 2', said('48.2'), said('70.0')],
      [{ edit: 'setTableCells', table: 'Slide 2/Table 2', cells: 'C3', content: [[{ text: words }]] }, 'Slide 2/Table 2/C3', said('48.2'), said('70.0')],
      [{ edit: 'addTable', slide: 'Slide 1', position: { x: 10, y: 10, width: 400 }, content: [['a', { text: words }]], name: 'New' }, 'Slide 1/New/B1', said('48.2'), said('70.0')],
    ]
    for (const [edit, at, before, after] of places) {
      const file = new TryDeck(start, { linked: one }), held = file.deck.margin.links.length, change = file.does(edit)
      const made = file.deck.margin.links.slice(held), marks = [1, 2].map((n) => `${at}/link ${n}`)
      expect([edit.edit, wordsAt(file.deck, at).endsWith(before), made.filter((l) => file.deck.addressOf(l.at)?.startsWith(at)).map((l) => file.deck.addressOf(l.at))]).toEqual([edit.edit, true, marks])
      expect(marks.map((m) => valueAt(file.deck, m)?.shown[0]?.[0])).toEqual(['48.2', '48.2'])
      const opened = readDeck(asFile(file.deck)).deck, next = new TryDeck(file.save(), { linked: two, names: 'u' })
      expect([wordsAt(opened, at).endsWith(before), checkPackage(OfficePackage.open(asFile(file.deck)))]).toEqual([true, []])
      next.does({ edit: 'updateLinks', links: 'all' })
      expect(wordsAt(next.deck, at).endsWith(after)).toBe(true)
      file.shared.takeBack(change)
      expect(file.save()).toEqual(saveSnapshot(new TryDeck(start).deck))
    }
  })
  it('D07 writes exactly the new words when they begin or end like a linked number that stood there', () => {
    for (const [shown, next] of [['5%', '6%'], ['5%', '15%'], ['(5.0)', '(6.0)'], ['€5', '€6']] as const) {
      const file = new TryDeck(start, { linked: { number: 5, shown, mark: 'q/r_1|one' } })
      file.does({ edit: 'setText', at: 'Slide 1/Title 1', text: [{ text: 'Grew ' }, { linked }, { text: ' again' }] }, { edit: 'setText', at: 'Slide 1/Title 1', text: `Grew ${next} again`, linksMayGo: true })
      expect(wordsAt(file.deck, 'Slide 1/Title 1')).toBe(`Grew ${next} again`)
    }
  })
  it('L01 makes nothing of the text when one of its numbers cannot be linked', () => {
    const file = new TryDeck(start), done = file.tries({ edit: 'setText', at: 'Slide 1/Title 1', text: words })
    expect(isRefusal(done) ? done.message : 'done').toContain('Model!C12')
    expect(file.save()).toEqual(start)
  })
})
