import { calendarOf, dateText, languageOf } from './date-text.ts'
import { decimalOf } from './decimal.ts'
import { readFormat, type Condition, type FormatCode, type Section } from './format-code.ts'
import { fractionRounds, fractionText } from './fraction-text.ts'
import { generalText } from './general.ts'
import { numberText, scientificText } from './number-text.ts'
import { ShownText, type Fill, type Skip } from './shown-text.ts'

export { calendarOf, readFormat }
export interface FormatOptions {
  readonly date1904?: boolean | undefined
  readonly locale?: string | undefined
  readonly width?: number | undefined
  readonly hideRoundedMinus?: boolean
}
export interface Shown {
  readonly text: string
  readonly colour: string | undefined
  readonly fill: Fill | undefined
  readonly skips: readonly Skip[]
  readonly impossible: boolean
  readonly general: boolean
}
export type Formattable = number | string | boolean | null

export const formatNumber = (value: Formattable, format: string, options: FormatOptions = {}): Shown =>
  showWith(value, readFormat(format), options)

export class NumberFormats {
  readonly #read = new Map<string, FormatCode>()
  readonly #options: FormatOptions
  constructor(options: FormatOptions = {}) {
    this.#options = options
  }
  readonly code = (format: string): FormatCode => {
    const known = this.#read.get(format)
    if (known !== undefined) return known
    const code = readFormat(format)
    this.#read.set(format, code)
    return code
  }
  readonly show = (value: Formattable, format: string, width?: number): Shown =>
    showWith(value, this.code(format), width === undefined ? this.#options : { ...this.#options, width })
  readonly isDate = (format: string): boolean => isDateFormat(this.code(format))
}
export const isDateFormat = (code: FormatCode): boolean => {
  const kind = code.sections[0]?.kind
  return kind === 'date' || kind === 'system_date' || kind === 'system_time'
}

const plain = (text: string): Shown => ({
  text,
  colour: undefined,
  fill: undefined,
  skips: [],
  impossible: false,
  general: false,
})

export function showWith(value: Formattable, code: FormatCode, options: FormatOptions = {}): Shown {
  if (value === null) return plain('')
  if (typeof value === 'boolean')
    return code.sections[3] === undefined ? plain(value ? 'TRUE' : 'FALSE') : showText(value ? 'TRUE' : 'FALSE', code)
  if (typeof value === 'string') return showText(value, code)
  if (!Number.isFinite(value)) return plain('#NUM!')
  const chosen = choose(value, code)
  if (chosen === undefined) return { ...plain(''), impossible: true }
  return showNumber(value, chosen.section, chosen.signed, options)
}
function showText(value: string, code: FormatCode): Shown {
  const last = code.sections.at(-1),
    section = code.sections[3] ?? (last?.kind === 'text' ? last : undefined)
  if (section === undefined || section.kind === 'general') return plain(value)
  const out = new ShownText()
  for (const p of section.pieces)
    if (p.kind === 'value') out.text(value)
    else out.piece(p)
  return {
    text: out.shown,
    colour: section.colour,
    fill: out.fill,
    skips: out.skips,
    impossible: false,
    general: false,
  }
}
const fits = (value: number, { compare, value: than }: Condition): boolean => {
  switch (compare) {
    case '<':
      return value < than
    case '<=':
      return value <= than
    case '>':
      return value > than
    case '>=':
      return value >= than
    case '=':
      return value === than
    case '<>':
      return value !== than
  }
}
const general: Readonly<Section> = {
  kind: 'general',
  pieces: [{ kind: 'general' }],
  colour: undefined,
  condition: undefined,
  grouped: false,
  shift: 0,
  language: undefined,
}

function choose(value: number, code: FormatCode): { readonly section: Section; readonly signed: boolean } | undefined {
  const numbers =
    code.sections.length < 4 && code.sections.length > 1 && code.sections.at(-1)?.kind === 'text'
      ? code.sections.slice(0, -1)
      : code.sections.slice(0, 3)
  const [first = general, second, third] = numbers
  if (second === undefined)
    return first.condition === undefined || fits(value, first.condition)
      ? { section: first, signed: true }
      : { section: general, signed: true }
  if (!code.conditional)
    return value > 0 || (value === 0 && third === undefined)
      ? { section: first, signed: false }
      : value < 0
        ? { section: second, signed: false }
        : { section: third ?? first, signed: false }
  if (fits(value, first.condition ?? { compare: '>', value: 0 }))
    return { section: first, signed: !onlyNegative(first.condition) }
  if (second.condition === undefined ? third === undefined || value < 0 : fits(value, second.condition))
    return { section: second, signed: !onlyNegative(second.condition) }
  return third === undefined ? undefined : { section: third, signed: true }
}
const onlyNegative = (condition: Condition | undefined): boolean =>
  condition !== undefined &&
  ((condition.value < 0 && (condition.compare === '<' || condition.compare === '<=' || condition.compare === '=')) ||
    (condition.value === 0 && condition.compare === '<'))

const showsMinus = ({ pieces }: Section): boolean => pieces.some((p) => p.kind === 'text' && /[-−–(]/.test(p.text))
export function roundsNumber(value: number, format: string): boolean {
  const chosen = choose(value, readFormat(format)),
    section = chosen?.section
  if (section === undefined) return true
  if (section.kind === 'date' || section.kind === 'system_date' || section.kind === 'system_time') return false
  if (section.shift < 0 || (value < 0 && chosen?.signed === false && !showsMinus(section))) return true
  if (section.kind === 'general' || section.kind === 'text') return Number(generalText(value)) !== value
  if (section.kind === 'fraction') return fractionRounds(value, section)
  if (!section.pieces.some((p) => p.kind === 'digit')) return true
  if (value === 0) return !section.pieces.some((p) => p.kind === 'digit' && p.mark === '0')
  const x = decimalOf(value),
    power = section.pieces.findIndex((p) => p.kind === 'power'),
    pieces = power < 0 ? section.pieces : section.pieces.slice(0, power),
    point = pieces.findIndex((p) => p.kind === 'point'),
    places = point < 0 ? 0 : pieces.slice(point).filter((p) => p.kind === 'digit').length,
    step = Math.max(1, pieces.filter((p) => p.kind === 'digit').length - places),
    digits = power < 0 ? x.point + section.shift : x.point - step * Math.floor((x.point - 1) / step)
  return x.digits.length > digits + places
}
function showNumber(value: number, section: Section, signed: boolean, options: FormatOptions): Shown {
  const out = new ShownText(),
    language = languageOf(undefined, options.locale)
  let impossible = false
  const negative =
    signed && value < 0 && section.kind !== 'date' && decimalOf(value).digits !== '' && section.pieces.length > 0
  const afterRounding = section.kind === 'number' && options.hideRoundedMinus === true
  if (negative && !afterRounding) out.text('-')
  switch (section.kind) {
    case 'general':
    case 'text':
      for (const p of section.pieces) {
        if (p.kind !== 'general' && p.kind !== 'value') {
          out.piece(p)
          continue
        }
        const text = generalText(
          Math.abs(value),
          options.width === undefined ? undefined : options.width - out.shown.length,
          language.point,
        )
        if (text === undefined) impossible = true
        else out.text(text)
      }
      break
    case 'number':
      numberText(out, value, section, language, negative && afterRounding)
      break
    case 'scientific':
      scientificText(out, value, section, language)
      break
    case 'fraction':
      fractionText(out, value, section)
      break
    case 'date':
      impossible = !dateText(
        out,
        value,
        section,
        languageOf(section.language, options.locale),
        options.date1904 === true,
      )
      break
    case 'system_date':
    case 'system_time':
      return showNumber(
        value,
        readFormat(section.kind === 'system_date' ? language.longDate : language.time).sections[0] ?? general,
        signed,
        options,
      )
  }
  return {
    text: impossible ? '' : out.shown,
    colour: section.colour,
    fill: out.fill,
    skips: out.skips,
    impossible,
    general: section.kind === 'general',
  }
}
