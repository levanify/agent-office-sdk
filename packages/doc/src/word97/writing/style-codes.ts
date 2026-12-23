import { child } from '@office/ooxml'
import { layeredParagraph } from '../../model/paragraph-format.ts'
import type { Formatting } from '../../model/formatting.ts'
import type { Style } from '../../model/style-sheet.ts'
import { Bytes, two, type Codes } from './bytes.ts'
import { layoutCodes, paragraphCodes, type ListPlaces } from './paragraph-codes.ts'
import { formatCodes, runCodes, type Naming } from './run-codes.ts'

const firstOwn = 15,
  noStyle = 0xfff,
  ownKind = 0xffe,
  known: ReadonlyMap<string, number> = new Map([
    ['normal', 0],
    ...Array.from({ length: 9 }, (_, i) => [`heading ${i + 1}`, i + 1] as const),
    ...Array.from({ length: 9 }, (_, i) => [`index ${i + 1}`, i + 10] as const),
    ...Array.from({ length: 9 }, (_, i) => [`toc ${i + 1}`, i + 19] as const),
    ['normal indent', 28],
    ['footnote text', 29],
    ['annotation text', 30],
    ['header', 31],
    ['footer', 32],
    ['caption', 34],
    ['table of figures', 35],
    ['footnote reference', 38],
    ['annotation reference', 39],
    ['line number', 40],
    ['page number', 41],
    ['endnote reference', 42],
    ['endnote text', 43],
    ['list', 47],
    ['list bullet', 48],
    ['list number', 49],
    ['title', 62],
    ['default paragraph font', 65],
    ['body text', 66],
    ['subtitle', 74],
    ['hyperlink', 85],
    ['followedhyperlink', 86],
    ['strong', 87],
    ['emphasis', 88],
  ])
const isKept = ({ kind }: Style): boolean => kind === 'paragraph' || kind === 'character'

export class StyleNumbers {
  readonly #numbers = new Map<string, number>()
  readonly #at = new Map<number, Style>()
  constructor(formatting: Formatting) {
    const all = formatting.sheet.all.filter(isKept),
      free = new Set(Array.from({ length: firstOwn }, (_, i) => i)),
      waiting: Style[] = []
    const seat = (style: Style, number: number): void => {
      this.#numbers.set(style.id, number)
      this.#at.set(number, style)
      free.delete(number)
    }
    for (const style of all) {
      const number = style.standard ? (style.kind === 'paragraph' ? 0 : 10) : known.get(style.name.toLowerCase())
      if (number !== undefined && number <= 10 && free.has(number) && (number > 0 || style.standard))
        seat(style, number)
      else waiting.push(style)
    }
    waiting.forEach((style, i) => {
      seat(style, firstOwn + i)
    })
  }
  readonly of = (id: string | undefined): number | undefined => (id === undefined ? undefined : this.#numbers.get(id))
  at(number: number): Style | undefined {
    return this.#at.get(number)
  }
  get count(): number {
    return Math.max(firstOwn, ...[...this.#at.keys()].map((n) => n + 1))
  }
}
interface Written {
  readonly name: string
  readonly kind: number
  readonly base: number
  readonly next: number
  readonly hidden: boolean
  readonly parts: readonly Codes[]
}
function written({ name, kind, base, next, hidden, parts }: Written): Uint8Array {
  const out = new Bytes()
    .word(known.get(name.toLowerCase()) ?? ownKind)
    .word(kind | (base << 4))
    .word(parts.length | (next << 4))
    .word(0)
    .word(hidden ? 2 : 0)
    .word(name.length)
    .text(name)
    .word(0)
  for (const part of parts) out.word(part.length).add(part).toNext(2)
  out.setWord(6, out.length)
  return out.done()
}
export function styleTable(
  formatting: Formatting,
  numbers: StyleNumbers,
  names: Naming,
  lists: ListPlaces,
): Uint8Array {
  const { sheet } = formatting,
    out = new Bytes().word(18).word(numbers.count).word(10).word(1).word(0x5b).word(firstOwn).word(0)
  for (const font of [sheet.defaults.run.font, sheet.defaults.run.eastAsianFont, sheet.defaults.run.font])
    out.word(names.fonts.of(font ?? 'Times New Roman'))
  const one = (style: Style, number: number): Written => {
    const own = child(style.element, 'w:pPr'),
      run = child(style.element, 'w:rPr'),
      parent = sheet.style(style.basedOn),
      hasParent = parent?.kind === style.kind && parent.id !== style.id,
      base = hasParent ? (numbers.of(parent.id) ?? noStyle) : noStyle,
      runs = [
        ...(hasParent || style.kind === 'character' ? [] : formatCodes({ size: 10, ...sheet.defaults.run }, names)),
        ...runCodes(run, names),
      ],
      paragraphs = [
        ...(hasParent ? [] : layoutCodes(layeredParagraph({ widows: true }, sheet.defaults.paragraph))),
        ...paragraphCodes(own, names, lists, style.id),
      ]
    return {
      name: style.name.slice(0, 200),
      kind: style.kind === 'paragraph' ? 1 : 2,
      base,
      next: numbers.of(style.next) ?? number,
      hidden: !style.shown,
      parts: style.kind === 'paragraph' ? [[...two(number), ...paragraphs], runs] : [runs],
    }
  }
  for (let number = 0; number < numbers.count; number++) {
    const style = numbers.at(number),
      made =
        style !== undefined
          ? written(one(style, number))
          : number === 0
            ? written({
                name: 'Normal',
                kind: 1,
                base: noStyle,
                next: 0,
                hidden: false,
                parts: [
                  [...two(0), ...layoutCodes(layeredParagraph({ widows: true }, sheet.defaults.paragraph))],
                  formatCodes({ size: 10, ...sheet.defaults.run }, names),
                ],
              })
            : number === 10
              ? written({ name: 'Default Paragraph Font', kind: 2, base: noStyle, next: 10, hidden: true, parts: [[]] })
              : undefined
    out.word(made?.length ?? 0)
    if (made !== undefined) out.add(made).toNext(2)
  }
  return out.done()
}
