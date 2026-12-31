import { Schema } from 'effect'
import { deck as type } from '@office/deck'
import { secret } from './chain-rules.ts'
import type { Asked, TryDeck } from './try-deck.ts'

const texts = [
  'EBITDA',
  'up 12%',
  'a\tb',
  'x\ny',
  '',
  'Net <x> & y',
  '\u6536\u76CA',
  '\u{1F600}',
  'A\u{1F468}\u200D\u{1F469}Z',
  'cafe\u0301',
]
export const numbersTimes =
  (factor: number) =>
  (seed: number): (() => number) => {
    let now = seed * factor
    return () => {
      now = (Math.imul(now, 1_664_525) + 1_013_904_223) >>> 0
      return now / 4_294_967_296
    }
  }
export class Dice {
  readonly #next: () => number
  constructor(next: () => number) {
    this.#next = next
  }
  to(most: number): number {
    return Math.floor(this.#next() * most)
  }
  one<T>(all: readonly [T, ...(readonly T[])]): T {
    return all[this.to(all.length)] ?? all[0]
  }
}
const mixed = (text: string): readonly unknown[] => [
  { text },
  { linked: { artifact: 'a_1', address: 'A!B1' } },
  { text: ' and', style: { bold: true } },
]
function anyEdit(file: TryDeck, dice: Dice): Asked {
  const { deck } = file,
    count = deck.slides.length
  if (count === 0) return { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'x' }
  const number = dice.to(count) + 1,
    slide = `Slide ${number}`,
    entry = deck.slides[number - 1],
    shapes = file.shapes(number),
    text = dice.one(['', ...texts])
  const general: readonly [Asked, ...(readonly Asked[])] = [
    {
      edit: 'addSlide',
      layout: dice.one(['Title Only', 'Two Content', 'Blank']),
      where: dice.one<unknown>(['start', { after: slide }]),
      notes: text,
    },
    { edit: 'duplicateSlide', slide },
    { edit: 'duplicateSlide', slide: 'Slide 2' },
    { edit: 'deleteSlides', slides: [slide] },
    { edit: 'moveSlides', slides: [slide], where: 'start' },
    { edit: 'setNotes', slide, text },
    { edit: 'setSlide', slide, hidden: dice.to(2) === 0, section: dice.one(['A', 'B', null]) },
    { edit: 'setFooter', number: true, text: 'f' },
    {
      edit: 'addShape',
      slide,
      kind: dice.one(['text', 'rect', 'line']),
      position: { x: dice.to(500), y: 10, width: 90, height: 40 },
      text,
    },
    { edit: 'addPicture', at: slide, upload: 'u_logo', description: 'Logo' },
    {
      edit: 'addTable',
      slide,
      position: { x: 1, y: 1, width: 300 },
      content: [
        ['a', '1'],
        ['b', '2'],
      ],
    },
    { edit: 'replaceText', find: 'e', replacement: text },
  ]
  const shape = shapes[dice.to(shapes.length)],
    at = `${entry?.id ?? ''}/${shape?.id ?? ''}`
  if (shape === undefined || dice.to(3) === 0) return dice.one(general)
  const from = dice.to(8),
    part = { from, to: from + dice.to(3) },
    cell = dice.one(['A1', 'B1', 'A2', 'B2', 'C3'])
  if (shape.kind === 'table')
    return dice.one<Asked>([
      { edit: 'insertTableRows', table: at, before: 1 + dice.to(2) },
      { edit: 'deleteTableRows', table: at, rows: [1 + dice.to(2)] },
      { edit: 'deleteTableColumns', table: at, columns: [1] },
      { edit: 'mergeTableCells', table: at, cells: dice.one(['A1:B1', 'A1:B2', 'B2:C3']), merge: dice.to(4) > 0 },
      { edit: 'setTableCells', table: at, cells: 'A1', content: [[text]] },
      { edit: 'setText', at: `${at}/${cell}`, text },
      { edit: 'setText', at: `${at}/${cell}`, text: mixed(text) },
      {
        edit: 'setTableCells',
        table: at,
        cells: cell,
        style: {
          borders: { [dice.one(['top', 'bottom', 'left', 'right'])]: dice.one<unknown>(['none', { width: 2 }]) },
        },
      },
      { edit: 'linkTo', at: `${at}/${cell}`, artifact: 'a_1', address: 'A!B1' },
      { edit: 'linkTo', at: `${at}/${cell}`, artifact: 'a_1', address: 'A!B1' },
      { edit: 'updateLinks', links: 'all' },
      { edit: 'citeSource', at: `${at}/${cell}`, web: 'https://example.com/' },
    ])
  const unseen = shape.element.children.some(
    (c) => typeof c !== 'string' && c.children.some((e) => typeof e !== 'string' && e.attributes['hidden'] === '1'),
  )
  if (unseen)
    return dice.one<Asked>([
      { edit: 'setText', at, text: `${secret} ${text}` },
      { edit: 'addComment', at, text: secret },
      { edit: 'citeSource', at, web: 'https://example.com/', quote: secret },
      { edit: 'copyShapes', shapes: [at], to: slide },
      { edit: 'copyShapes', shapes: shapes.map((s) => `${entry?.id ?? ''}/${s.id}`), to: dice.one([slide, 'Slide 1']) },
      { edit: 'arrangeShapes', shapes: [at], order: 'front' },
      { edit: 'setPosition', shapes: [at], moveX: 5 },
      { edit: 'deleteShapes', shapes: [at] },
    ])
  return dice.one<Asked>([
    { edit: 'setText', at, text },
    { edit: 'setText', at, text, part },
    { edit: 'setText', at, text: mixed(text), part, linksMayGo: true },
    { edit: 'setTextStyle', at, part, style: { italic: true } },
    { edit: 'updateLinks', links: 'all' },
    { edit: 'setTextStyle', at, style: { bold: true, size: 9 + dice.to(30) } },
    { edit: 'setParagraphStyle', at, style: { align: 'right', level: 2 } },
    { edit: 'setPosition', shapes: [at], moveX: 5, width: 20 + dice.to(300) },
    { edit: 'setShapeStyle', shapes: [at], look: { fill: '#336699' } },
    { edit: 'copyShapes', shapes: [at], to: slide },
    { edit: 'copyShapes', shapes: shapes.map((s) => `${entry?.id ?? ''}/${s.id}`), to: dice.one([slide, 'Slide 1']) },
    { edit: 'deleteShapes', shapes: [at] },
    { edit: 'arrangeShapes', shapes: [at], order: 'back' },
    { edit: 'groupShapes', shapes: shapes.map((s) => `${entry?.id ?? ''}/${s.id}`), group: true },
    { edit: 'addComment', at, text: 'Why?' },
    { edit: 'linkTo', at, artifact: 'a_1', address: 'A!B1' },
  ])
}
export function nextEdit(file: TryDeck, dice: Dice): Asked {
  const asked = anyEdit(file, dice),
    { edit, ...input } = asked
  const known = type.edits.find((e) => e.name === edit)
  if (known !== undefined) Schema.decodeUnknownSync(known.input)(input)
  return asked
}
