import { readFormat } from '@office/draw'
import { element, textOf, type Element } from '@office/ooxml'

type Section = ReturnType<typeof readFormat>['sections'][number]
type Piece = Section['pieces'][number]
interface Styled {
  readonly tag: string
  readonly parts: readonly Element[]
  readonly attributes?: Readonly<Record<string, string>>
}
const text = (words: string): Element => element('number:text', {}, [words])
function wordsOf(piece: Piece): Element | undefined {
  if (piece.kind === 'text') return text(piece.text)
  if (piece.kind === 'skip') return text(' ')
  return piece.kind === 'fill' ? element('number:fill-character', {}, [piece.character]) : undefined
}
function joined(parts: readonly Element[]): readonly Element[] {
  const out: Element[] = []
  for (const part of parts) {
    const last = out.at(-1)
    if (part.name === 'number:text' && last?.name === 'number:text')
      out.splice(-1, 1, text(textOf(last) + textOf(part)))
    else out.push(part)
  }
  return out
}
const isDigit = (piece: Piece): boolean => piece.kind === 'digit'
const zeros = (pieces: readonly Piece[]): number => pieces.filter((p) => p.kind === 'digit' && p.mark === '0').length
const digits = (pieces: readonly Piece[]): number => pieces.filter(isDigit).length
function framed(
  pieces: readonly Piece[],
  isInside: (piece: Piece) => boolean,
  inside: (pieces: readonly Piece[]) => Element | undefined,
): readonly Element[] | undefined {
  const from = pieces.findIndex(isInside),
    to = pieces.findLastIndex(isInside)
  if (from < 0) return pieces.map(wordsOf).filter((part) => part !== undefined)
  const middle = inside(pieces.slice(from, to + 1))
  if (middle === undefined) return undefined
  return [...pieces.slice(0, from).map(wordsOf), middle, ...pieces.slice(to + 1).map(wordsOf)].filter(
    (part) => part !== undefined,
  )
}
function plainNumber({ grouped, shift }: Section, percents: number) {
  return (pieces: readonly Piece[]): Element | undefined => {
    const point = pieces.findIndex((p) => p.kind === 'point'),
      whole = point < 0 ? pieces : pieces.slice(0, point),
      below = point < 0 ? [] : pieces.slice(point + 1)
    if (below.some((p) => !isDigit(p)) || whole.some((p) => p.kind !== 'digit' && p.kind !== 'text')) return undefined
    const embedded = whole.flatMap((p, i) =>
      p.kind === 'text'
        ? [element('number:embedded-text', { 'number:position': digits(whole.slice(i)) }, [p.text])]
        : [],
    )
    const thousands = (percents * 2 - shift) / 3
    if (!Number.isInteger(thousands) || thousands < 0 || thousands > 4) return undefined
    return element(
      'number:number',
      {
        'number:decimal-places': below.length,
        'number:min-decimal-places': zeros(below),
        'number:min-integer-digits': zeros(whole),
        'number:grouping': grouped ? 'true' : undefined,
        'number:display-factor': thousands === 0 ? undefined : '1' + '000'.repeat(thousands),
      },
      embedded,
    )
  }
}
function scientific(pieces: readonly Piece[]): Element | undefined {
  const power = pieces.findIndex((p) => p.kind === 'power'),
    mark = pieces[power],
    head = pieces.slice(0, power),
    tail = pieces.slice(power + 1),
    point = head.findIndex((p) => p.kind === 'point'),
    whole = point < 0 ? head : head.slice(0, point),
    below = point < 0 ? [] : head.slice(point + 1)
  if (mark?.kind !== 'power' || [...whole, ...below, ...tail].some((p) => !isDigit(p))) return undefined
  return element('number:scientific-number', {
    'number:decimal-places': below.length,
    'number:min-decimal-places': zeros(below),
    'number:min-integer-digits': zeros(whole),
    'number:min-exponent-digits': Math.max(1, digits(tail)),
    'number:exponent-interval': digits(whole) > 1 ? digits(whole) : undefined,
    'number:forced-exponent-sign': mark.plus ? 'true' : 'false',
  })
}
function fraction(pieces: readonly Piece[]): Element | undefined {
  const over = pieces.findIndex((p) => p.kind === 'over' || p.kind === 'over_fixed'),
    line = pieces[over],
    head = pieces.slice(0, over),
    gap = head.findLastIndex((p) => p.kind === 'text' || p.kind === 'skip'),
    above = head.slice(gap + 1),
    whole = head.slice(0, Math.max(0, gap)),
    below = pieces.slice(over + 1)
  if (line === undefined || [...above, ...whole, ...below].some((p) => !isDigit(p)) || digits(above) === 0)
    return undefined
  return element('number:fraction', {
    'number:min-integer-digits': gap < 0 ? undefined : zeros(whole),
    'number:min-numerator-digits': Math.max(1, digits(above)),
    'number:min-denominator-digits': line.kind === 'over_fixed' ? line.text.length : Math.max(1, digits(below)),
    'number:denominator-value': line.kind === 'over_fixed' ? line.by : undefined,
    'number:max-denominator-value':
      line.kind === 'over_fixed' ? undefined : '9'.repeat(Math.max(1, Math.min(6, digits(below)))),
  })
}
const long = (isLong: boolean) => (isLong ? 'long' : undefined)
function momentPart(piece: Piece, next: Piece | undefined): Element | undefined {
  const decimals = next?.kind === 'split_second' ? next.count : undefined
  if (piece.kind === 'half_day') return element('number:am-pm')
  if (piece.kind === 'elapsed')
    return element({ h: 'number:hours', m: 'number:minutes', s: 'number:seconds' }[piece.letter], {
      'number:style': long(piece.count > 1),
      'number:decimal-places': piece.letter === 's' ? decimals : undefined,
    })
  if (piece.kind === 'point') return text('.')
  if (piece.kind !== 'date') return wordsOf(piece)
  const { letter, count } = piece
  switch (letter) {
    case 'y':
      return element('number:year', { 'number:style': long(count > 2) })
    case 'm':
      return count > 4
        ? undefined
        : element('number:month', {
            'number:textual': count > 2 ? 'true' : undefined,
            'number:style': long(count === 2 || count === 4),
          })
    case 'd':
      return element(count > 2 ? 'number:day-of-week' : 'number:day', {
        'number:style': long(count === 2 || count > 3),
      })
    case 'h':
      return element('number:hours', { 'number:style': long(count > 1) })
    case 'min':
      return element('number:minutes', { 'number:style': long(count > 1) })
    case 's':
      return element('number:seconds', { 'number:style': long(count > 1), 'number:decimal-places': decimals })
    case 'b':
      return undefined
  }
}
function moment({ pieces, language }: Section): Styled | undefined {
  const parts: Element[] = []
  for (const [i, piece] of pieces.entries()) {
    if (piece.kind === 'split_second') {
      const before = pieces[i - 1]
      if ((before?.kind === 'date' || before?.kind === 'elapsed') && before.letter === 's') continue
      return undefined
    }
    const part = momentPart(piece, pieces[i + 1])
    if (part === undefined) return undefined
    parts.push(part)
  }
  const hasDay = pieces.some((p) => p.kind === 'date' && ['y', 'm', 'd'].includes(p.letter)),
    counted = pieces.some((p) => p.kind === 'elapsed')
  return hasDay && counted
    ? undefined
    : {
        tag: hasDay ? 'number:date-style' : 'number:time-style',
        parts,
        attributes: {
          ...(counted ? { 'number:truncate-on-overflow': 'false' } : {}),
          ...(language === 0x409 ? { 'number:language': 'en', 'number:country': 'US' } : {}),
        },
      }
}
function styled(section: Section): Styled | undefined {
  const { kind, pieces } = section
  const number = (tag: string, parts: readonly Element[] | undefined): Styled | undefined =>
    parts === undefined ? undefined : { tag, parts }
  switch (kind) {
    case 'date':
      return moment(section)
    case 'text':
      return number(
        'number:text-style',
        framed(
          pieces,
          (p) => p.kind === 'value',
          () => element('number:text-content'),
        ),
      )
    case 'general':
      return number(
        'number:number-style',
        framed(
          pieces,
          (p) => p.kind === 'general',
          () => element('number:number', { 'number:min-integer-digits': 1 }),
        ),
      )
    case 'number': {
      const percents = pieces.filter((p) => p.kind === 'text' && p.text === '%').length,
        isShare = percents === 1 && section.shift <= 2 && (2 - section.shift) % 3 === 0,
        inside = (p: Piece) => p.kind === 'digit' || p.kind === 'point'
      return number(
        isShare ? 'number:percentage-style' : 'number:number-style',
        framed(pieces, inside, plainNumber(section, isShare ? percents : 0)),
      )
    }
    case 'scientific':
      return number(
        'number:number-style',
        framed(pieces, (p) => p.kind === 'digit' || p.kind === 'point' || p.kind === 'power', scientific),
      )
    case 'fraction':
      return number(
        'number:number-style',
        framed(pieces, (p) => p.kind === 'digit' || p.kind === 'over' || p.kind === 'over_fixed', fraction),
      )
    case 'system_date':
    case 'system_time':
      return undefined
  }
}
type Condition = NonNullable<Section['condition']>
const saying = ({ compare, value }: Condition): string => `value()${compare === '<>' ? '!=' : compare}${value}`
const only = (compare: Condition['compare']): Condition => ({ compare, value: 0 })
interface Branch {
  readonly section: Section
  readonly when: Condition
}
function branches(
  numbers: readonly Section[],
): { readonly base: Section; readonly maps: readonly Branch[] } | undefined {
  const [first, second, third] = numbers
  if (first === undefined) return undefined
  if (second === undefined) return first.condition === undefined ? { base: first, maps: [] } : undefined
  const stated = numbers.some((s) => s.condition !== undefined)
  if (third === undefined)
    return { base: second, maps: [{ section: first, when: first.condition ?? only(stated ? '>' : '>=') }] }
  return {
    base: third,
    maps: [
      { section: first, when: first.condition ?? only('>') },
      { section: second, when: second.condition ?? only('<') },
    ],
  }
}
const isPlainText = ({ pieces, colour }: Section): boolean =>
  colour === undefined &&
  pieces.some((p) => p.kind === 'value') &&
  pieces.every((p) => p.kind === 'value' || p.kind === 'skip' || p.kind === 'fill')
export function odsFormat(code: string, name: string): readonly Element[] | undefined {
  const { sections } = readFormat(code.replaceAll(/\[\$-(?:F800|F400|x-sysdate|x-systime)\]/gi, '')),
    last = sections.at(-1),
    spoken = sections[3] ?? (last?.kind === 'text' ? last : undefined),
    numbers = sections.filter((s) => s !== spoken).slice(0, 3),
    told = spoken === undefined || (numbers.length > 0 && isPlainText(spoken)) ? undefined : spoken
  const split = numbers.length === 0 ? undefined : branches(numbers)
  if (numbers.length > 0 && split === undefined) return undefined
  const made: Element[] = []
  const write = (section: Section, own: string, maps: readonly Branch[]): boolean => {
    const style = styled(section)
    if (style === undefined) return false
    const { colour } = section
    made.push(
      element(style.tag, { 'style:name': own, ...style.attributes }, [
        ...(colour === undefined ? [] : [element('style:text-properties', { 'fo:color': colour })]),
        ...joined(style.parts),
        ...maps.map(({ when }, i) =>
          element('style:map', { 'style:condition': saying(when), 'style:apply-style-name': `${name}P${i}` }),
        ),
      ]),
    )
    return true
  }
  const base = told ?? split?.base
  if (
    base === undefined ||
    (told !== undefined && (numbers.length === 1 || numbers.some((s) => s.condition !== undefined)))
  )
    return undefined
  const maps = [
    ...(split?.maps ?? []),
    ...(told === undefined || split === undefined
      ? []
      : [{ section: split.base, when: split.maps.length === 2 ? only('=') : only('<') }]),
  ]
  if (maps.some(({ section }, i) => !write(section, `${name}P${i}`, []))) return undefined
  return write(base, name, maps) ? made : undefined
}
export class OdsFormats {
  readonly #names = new Map<string, string | undefined>()
  readonly #styles: (readonly Element[])[] = []
  readonly nameOf = (code: string): string | undefined => {
    if (/^general$/i.test(code)) return undefined
    if (this.#names.has(code)) return this.#names.get(code)
    const number = `N${this.#names.size + 1}`,
      made = odsFormat(code, number),
      name = made === undefined ? undefined : 'C' + number
    this.#names.set(code, name)
    if (made !== undefined)
      this.#styles.push([
        ...made,
        element('style:style', {
          'style:name': name,
          'style:family': 'table-cell',
          'style:data-style-name': number,
        }),
      ])
    return name
  }
  get styles(): readonly Element[] {
    return this.#styles.flat()
  }
}
