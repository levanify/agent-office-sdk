import type { RawEdit } from '@office/core'
import { describe, expect, it } from 'vitest'
import { openedFrom } from './sample-document.ts'
import { startWith } from './two-authors.ts'
import { unlikePairs } from './unlike-pairs.ts'

const words = ['one', 'two', 'three'], cell = (text: string): string => `${text} a\n${text} b`
const start = startWith([
  { edit: 'insertBlocks', where: 'start', blocks: words.map((w) => ({ paragraph: `text ${w}` })) },
  { edit: 'addFootnote', at: 'paragraph 1', text: 'note one\nnote two\nnote three' },
  { edit: 'setHeaderFooter', kind: 'footer', content: words.map((w) => ({ paragraph: `foot ${w}` })) },
  { edit: 'addTable', where: 'end', content: [[cell('left'), cell('right')]] },
])
const placesIn = (which: RegExp): readonly string[] => { const { reader } = openedFrom(start), found: string[] = []; for (const story of reader.stories) for (const b of story.blocks) for (const p of b.name === 'w:footnote' ? b.children : b.name === 'w:tbl' ? reader.paragraphsOf(b) : [b]) if (typeof p !== 'string' && which.test(reader.inline(p).text)) found.push(p.attributes['k'] ?? ''); return found }
const inEach = { text: placesIn(/^text/), notes: placesIn(/note (one|two|three)/), footer: placesIn(/^foot/), cells: placesIn(/(left|right) [ab]/) }
function editsOn(at: readonly string[], elsewhere: readonly string[]): readonly RawEdit[] {
  const [first = '', second = '', third = ''] = at, [there = ''] = elsewhere, beside = [{ before: first }, { after: first }, { after: second }, { after: third }]
  return [
    ...beside.map((where) => ({ edit: 'insertBlocks', where, blocks: [{ paragraph: 'new' }] })), ...beside.flatMap((where) => [[second], [third], [there], [first, third]].map((blocks) => ({ edit: 'moveBlocks', blocks, where }))), ...[[first], [second], [first, second], at].map((blocks) => ({ edit: 'deleteBlocks', blocks })),
    { edit: 'moveBlocks', blocks: at, where: { after: there } }, { edit: 'moveBlocks', blocks: [second], where: 'end' }, { edit: 'splitParagraph', at: first, offset: 0 }, { edit: 'splitParagraph', at: second, offset: 3 }, { edit: 'joinParagraphs', first }, { edit: 'joinParagraphs', first: second }, { edit: 'setText', at: second, text: 'two\nlines' },
  ]
}
describe('two people who put, move, delete, split and join beside each other', () => {
  it.each([['the text', inEach.text, inEach.cells], ['a footnote', inEach.notes, inEach.text], ['a footer', inEach.footer, inEach.text], ['a cell', inEach.cells, inEach.text]] as const)('E02 ends the same in both orders, and the first is taken back exactly, in %s', (_what, at, elsewhere) => {
    expect(at.length).toBeGreaterThan(2)
    const edits = editsOn(at, elsewhere)
    expect(unlikePairs(start, edits, edits)).toEqual([])
  }, 60_000)
})
