import { Schema } from 'effect'
import { describe, expect, it } from 'vitest'
import { isRefusal, UserText, type Recorded } from '@office/core'
import { element, everyElement } from '@office/ooxml'
import type { DeckReader } from '@office/deck'
import { asFile, filled, partsWith, TryDeck, type Asked, type LinkedNumber } from './try-deck.ts'

const start = filled().save(),
  linked: LinkedNumber = { number: 48.2, shown: '48.2', mark: 'q|one' },
  mark = 'qxlaterzv'
type Steps = readonly Asked[]
const addSlide: Asked = {
    edit: 'addSlide',
    layout: 'Title and Content',
    where: 'end',
    title: 'Fresh',
    texts: ['One\nTwo'],
  },
  place = { x: 40, y: 300, width: 200, height: 90 }
const addBox: Asked = { edit: 'addShape', slide: 'Slide 1', kind: 'rect', position: place, text: 'New' },
  addTable: Asked = {
    edit: 'addTable',
    slide: 'Slide 3',
    position: { x: 40, y: 20, width: 300 },
    content: [
      ['a', 'b'],
      ['c', 'd'],
    ],
  }
const data = { labels: ['x'], series: [{ name: mark, values: [1] }] },
  addChart: Asked = {
    edit: 'addChart',
    on: 'Slide 1',
    kind: 'column',
    title: 'Fresh',
    data: { labels: ['x'], series: [{ name: 'S', values: [1] }] },
  }
const rows: Asked = { edit: 'insertTableRows', table: 'Slide 2/Table 2', before: 4, content: [['2028', '150', '95']] },
  columns: Asked = { edit: 'insertTableColumns', table: 'Slide 2/Table 2', before: 4, content: [['New'], ['1'], ['2']] }
const works: readonly (readonly [string, Steps, Steps])[] = [
  ['the title of a new slide', [addSlide], [{ edit: 'setText', at: 'Slide 4/Title 1', text: mark }]],
  ['a shape on a new slide', [addSlide], [{ ...addBox, slide: 'Slide 4', text: mark }]],
  ['the notes of a new slide', [addSlide], [{ edit: 'setNotes', slide: 'Slide 4', text: mark }]],
  [
    'the notes of a new slide that had some',
    [{ ...addSlide, notes: 'Mine' }],
    [{ edit: 'setNotes', slide: 'Slide 4', text: mark }],
  ],
  [
    'the notes of a copied slide',
    [{ edit: 'duplicateSlide', slide: 'Slide 1' }],
    [{ edit: 'setNotes', slide: 'Slide 2', text: mark }],
  ],
  [
    'the chart of a copied slide',
    [{ edit: 'duplicateSlide', slide: 'Slide 3' }],
    [{ edit: 'setChartData', chart: 'Slide 4/Chart 6', data }],
  ],
  [
    'a table on a copied slide',
    [{ edit: 'duplicateSlide', slide: 'Slide 2' }],
    [{ edit: 'setTableCells', table: 'Slide 3/Table 2', cells: 'A1', content: [[mark]] }],
  ],
  ['a chart on a new slide', [addSlide], [{ ...addChart, on: 'Slide 4', title: mark }]],
  ['a comment on a new slide', [addSlide], [{ edit: 'addComment', at: 'Slide 4/Title 1', text: mark }]],
  [
    'a source on a new slide',
    [addSlide],
    [{ edit: 'citeSource', at: 'Slide 4/Title 1', web: `https://example.com/${mark}`, quote: 'x' }],
  ],
  ['the text of a new shape', [addBox], [{ edit: 'setText', at: 'Slide 1/Rectangle 3', text: mark }]],
  [
    'the description of a new shape',
    [addBox],
    [{ edit: 'setShapeStyle', shapes: ['Slide 1/Rectangle 3'], look: { description: mark } }],
  ],
  [
    'a link in a new shape',
    [addBox],
    [{ edit: 'setHyperlink', at: 'Slide 1/Rectangle 3', part: { find: 'New' }, to: `https://example.com/${mark}` }],
  ],
  ['a comment on a new shape', [addBox], [{ edit: 'addComment', at: 'Slide 1/Rectangle 3', text: mark }]],
  [
    'a shape within a new group',
    [
      addBox,
      { ...addBox, text: 'Other' },
      { edit: 'groupShapes', shapes: ['Slide 1/Rectangle 3', 'Slide 1/Rectangle 4'], group: true },
    ],
    [{ edit: 'setText', at: 'Slide 1/Rectangle 4', text: mark }],
  ],
  ['a cell of a new table', [addTable], [{ edit: 'setText', at: 'Slide 3/Table 7/A1', text: mark }]],
  [
    'a row of a new table',
    [addTable],
    [{ edit: 'insertTableRows', table: 'Slide 3/Table 7', before: 3, content: [[mark, 'x']] }],
  ],
  ['a cell of a new row', [rows], [{ edit: 'setText', at: 'Slide 2/Table 2/A4', text: mark }]],
  ['a comment on a cell of a new row', [rows], [{ edit: 'addComment', at: 'Slide 2/Table 2/A4', text: mark }]],
  [
    'a source on a cell of a new column',
    [columns],
    [{ edit: 'citeSource', at: 'Slide 2/Table 2/D2', web: `https://example.com/${mark}`, quote: 'x' }],
  ],
  [
    'a link that leads to a new slide',
    [addSlide],
    [{ edit: 'setHyperlink', at: 'Slide 1/Title 1', to: 'Slide 4', tip: mark }],
  ],
  [
    'a shape that leads to a new slide',
    [addSlide],
    [{ edit: 'setHyperlink', at: 'Slide 2/Picture 3', to: 'Slide 4', tip: mark }],
  ],
  [
    'a column over a new row',
    [rows],
    [{ edit: 'insertTableColumns', table: 'Slide 2/Table 2', before: 4, content: [['a'], ['b'], ['c'], [mark]] }],
  ],
  ['a cell of a new column', [columns], [{ edit: 'setText', at: 'Slide 2/Table 2/D2', text: mark }]],
  [
    'a row over a new column',
    [columns],
    [{ edit: 'insertTableRows', table: 'Slide 2/Table 2', before: 4, content: [['a', 'b', 'c', mark]] }],
  ],
  [
    'notes that were new',
    [{ edit: 'setNotes', slide: 'Slide 2', text: 'Mine' }],
    [{ edit: 'setNotes', slide: 'Slide 2', text: mark }],
  ],
  ['the data of a new chart', [addChart], [{ edit: 'setChartData', chart: 'Slide 1/Chart 3', data }]],
  ['the title of a new chart', [addChart], [{ edit: 'setChartText', chart: 'Slide 1/Chart 3', title: mark }]],
  [
    'a footer that was new',
    [{ edit: 'setFooter', slides: ['Slide 2'], text: 'Mine' }],
    [{ edit: 'setFooter', slides: ['Slide 2'], text: mark }],
  ],
  [
    'a section that was new',
    [{ edit: 'setSlide', slide: 'Slide 2', section: 'Mine' }],
    [{ edit: 'setSlide', slide: 'Slide 3', section: mark }],
  ],
]
function isWhole(deck: DeckReader): boolean {
  const { comments, sources, links } = deck.margin,
    here = new Set<string>(deck.slides.map((s) => s.path))
  const leads = deck.slides
    .flatMap((s) => [...everyElement(deck.tree(s.path) ?? element('p:sld'))])
    .flatMap((e) =>
      e.name === 'a:hlinkClick' ? [/^in\|[^|]*\/slide\|(.*)$/.exec(e.attributes['r:id'] ?? '')?.[1]] : [],
    )
  return (
    [...comments, ...sources, ...links].every(
      (x) => deck.addressOf(Schema.decodeUnknownSync(UserText)(x.at)) !== undefined,
    ) && leads.every((to) => to === undefined || here.has(to))
  )
}
interface Undone {
  readonly noticed: boolean
  readonly kept: boolean
}
function undone(mine: Steps, theirs: Steps): Undone {
  const file = new TryDeck(start, { linked }),
    first: Recorded = file.does(...mine),
    since = file.does(...theirs)
  if (partsWith(asFile(file.deck), mark).length + partsWith(file.save(), mark).length === 0)
    throw new Error('The other person wrote nothing')
  const back = file.shared.accept(first.undo, undefined, {}, 'undo')
  if ('refusal' in back) return { noticed: isRefusal(back.refusal), kept: true }
  return {
    noticed: file.shared.clashes(back.touched, since.touched),
    kept: partsWith(file.save(), mark).length > 0 && isWhole(file.deck),
  }
}
describe('taking back something in which somebody else has worked since', () => {
  it.each(works)('E08 does not lose without a word %s', (_name, mine, theirs) => {
    const { noticed, kept } = undone(mine, theirs)
    expect(noticed || kept).toBe(true)
  })
})
