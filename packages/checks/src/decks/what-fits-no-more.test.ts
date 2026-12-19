import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'
import { loadFonts, type FontBook } from '@office/draw'
import { fitsNoMore, searchEntries } from '@office/deck'
import { filled, TryDeck, type Asked } from './try-deck.ts'

const box = { x: 60, y: 120, width: 200, height: 60 } as const, words = 'Margins held in every region of the group. '.repeat(120)
describe('what an edit of a slide made too big', () => {
  let fonts: FontBook
  beforeAll(async () => { fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url))) })
  const after = (file: TryDeck, ...edits: readonly Asked[]): readonly string[] => fitsNoMore(file.deck, file.does(...edits), fonts).map((e) => `${e.place}: ${e.error}`)
  const empty = (): TryDeck => { const file = new TryDeck(); file.does({ edit: 'addSlide', layout: 'Blank', where: 'end' }, { edit: 'addSlide', layout: 'Blank', where: 'end' }); return file }

  it('T04 names text that does not fit, once, and not again for a change beside it', () => {
    const file = empty()
    expect(after(file, { edit: 'addShape', slide: 'Slide 1', kind: 'rect', position: box, text: 'Short' })).toEqual([])
    const name = `Slide 1/${file.names(1)[0] ?? ''}`
    expect(after(file, { edit: 'setText', at: name, text: words })).toEqual([`${name}: Text does not fit its height`])
    expect(after(file, { edit: 'addShape', slide: 'Slide 1', kind: 'rect', position: { x: 700, y: 400, width: 80, height: 40 } })).toEqual([])
    expect(after(file, { edit: 'setText', at: name, text: 'Short again' })).toEqual([])
  })
  it('T04 names what leaves the slide, partly or wholly, and a table that grew beyond it', () => {
    const file = empty()
    file.does({ edit: 'addShape', slide: 'Slide 1', kind: 'rect', position: box, text: 'Short' }, { edit: 'addTable', slide: 'Slide 2', position: { x: 60, y: 440, width: 400 }, content: [['a', 'b'], ['1', '2']] })
    const shape = `Slide 1/${file.names(1)[0] ?? ''}`, table = `Slide 2/${file.names(2)[0] ?? ''}`
    expect(after(file, { edit: 'setPosition', shapes: [shape], x: -40 })).toEqual([`${shape}: Cut off at the edge of the slide`])
    expect(after(file, { edit: 'setPosition', shapes: [shape], x: 3_000 })).toEqual([`${shape}: Outside the slide`])
    expect(after(file, { edit: 'setText', at: `${table}/A1`, text: words.slice(0, 900) })).toEqual([`${table}: Cut off at the edge of the slide`])
  })
  it('T04 names words that lie on other words, and not a label on a card or on a picture', () => {
    const file = empty()
    file.does({ edit: 'addShape', slide: 'Slide 1', kind: 'rect', position: { x: 60, y: 100, width: 400, height: 200 } })
    expect(after(file, { edit: 'addShape', slide: 'Slide 1', kind: 'rect', position: { x: 80, y: 120, width: 200, height: 40 }, text: 'On the card' })).toEqual([])
    const first = `Slide 1/${file.names(1)[1] ?? ''}`, done = after(file, { edit: 'addShape', slide: 'Slide 1', kind: 'rect', position: { x: 90, y: 122, width: 200, height: 40 }, text: 'Over the words' })
    expect(done).toEqual([`Slide 1/${file.names(1)[2] ?? ''}: Covers ${first}`])
    expect(after(file, { edit: 'addPicture', at: 'Slide 2', upload: 'u_logo', position: { x: 60, y: 60, width: 500, height: 300 }, description: 'Photo' }, { edit: 'addShape', slide: 'Slide 2', kind: 'rect', position: { x: 80, y: 80, width: 200, height: 40 }, text: 'Caption' })).toEqual([])
  })
  it('T04 says nothing of what was there before, and nothing of a deck as we make it', () => {
    const file = filled(), all = file.deck.slides.length
    expect(after(file, { edit: 'duplicateSlide', slide: 'Slide 1' })).toEqual([])
    expect(after(file, { edit: 'setText', at: 'Slide 1/Title 1', text: 'Revenue grew 13%' }, { edit: 'setNotes', slide: 'Slide 1', text: words })).toEqual([])
    expect(file.deck.slides).toHaveLength(all + 1)
  })
})
describe('finding words in a long text of a slide', () => {
  it('T10 finds words anywhere in a long text, also across the place where it is divided', () => {
    const file = new TryDeck(), long = `${'margin '.repeat(900)}Wintergreen forecast ${'margin '.repeat(900)}Evergreen`
    file.does({ edit: 'addSlide', layout: 'Title and Content', where: 'end', title: 'Long', texts: [long], notes: long })
    const entries = searchEntries(file.deck), holds = (word: string): readonly string[] => [...new Set(entries.filter((e) => e.text.includes(word)).map((e) => `${e.shownAt} ${e.role}`))]
    expect([holds('Wintergreen forecast'), holds('Evergreen')]).toEqual([0, 1].map(() => ['Slide 1/Content Placeholder 2 viewer', 'Slide 1/Notes editor']))
    expect([entries.every((e) => e.text.length <= 4_000), new Set(entries.map((e) => e.place)).size === entries.length]).toEqual([true, true])
  })
})
