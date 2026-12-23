import { attribute, child, childrenOf, elementsOf, textOf, type Element } from '@office/ooxml'

const styleTags: ReadonlySet<string> = new Set([
  'number:number-style',
  'number:percentage-style',
  'number:currency-style',
  'number:date-style',
  'number:time-style',
  'number:text-style',
  'number:boolean-style',
])
const numberIn = (item: Element, name: string, most: number): number => {
  const text = attribute(item, name) ?? '0',
    value = /^\d{1,9}$/.test(text) ? Number(text) : 0
  return Math.min(value, most)
}
const isLong = (item: Element): boolean => attribute(item, 'number:style') === 'long'
const isTrue = (item: Element, name: string): boolean =>
  attribute(item, name) === 'true' || attribute(item, name) === '1'
function quoted(words: string, bare: RegExp): string {
  return words
    .split(/(")/)
    .map((part) => (part === '"' ? '\\"' : part === '' || bare.test(part) ? part : `"${part}"`))
    .join('')
}
const besideNumbers = /^[ $()+-]+$/,
  besideShares = /^[ $()+%-]+$/,
  besideDates = /^[ /:,.()-]+$/
function decimals(item: Element): string {
  const places = numberIn(item, 'number:decimal-places', 30),
    least =
      attribute(item, 'number:min-decimal-places') === undefined
        ? places
        : Math.min(places, numberIn(item, 'number:min-decimal-places', 30))
  return places === 0 ? '' : '.' + '0'.repeat(least) + '#'.repeat(places - least)
}
function wholeDigits(item: Element): string {
  const least = numberIn(item, 'number:min-integer-digits', 30),
    grouped = isTrue(item, 'number:grouping'),
    embedded = childrenOf(item, 'number:embedded-text').flatMap((part) => {
      const words = textOf(part)
      return words === '' ? [] : [{ at: numberIn(part, 'number:position', 30), words }]
    }),
    farthest = embedded.reduce((most, part) => Math.max(most, part.at + 1), grouped ? 4 : 1),
    all = '0'.repeat(least).padStart(Math.max(least, farthest), '#')
  let out = ''
  for (let i = 0; i < all.length; i++) {
    const right = all.length - i
    for (const part of embedded) if (part.at === right && i > 0) out += quoted(part.words, /^[ ()-]+$/)
    if (grouped && right % 3 === 0 && i > 0) out += ','
    out += all.charAt(i)
  }
  return out
}
function numberCode(item: Element, mayBeGeneral: boolean): string {
  if (
    mayBeGeneral &&
    attribute(item, 'number:decimal-places') === undefined &&
    !isTrue(item, 'number:grouping') &&
    numberIn(item, 'number:min-integer-digits', 30) <= 1 &&
    item.children.length === 0
  )
    return 'General'
  const [, thousands = ''] = /^1((?:000){0,4})$/.exec(attribute(item, 'number:display-factor') ?? '1') ?? []
  return wholeDigits(item) + decimals(item) + ','.repeat(thousands.length / 3)
}
function partCode(item: Element, bare: RegExp): string | undefined {
  switch (item.name) {
    case 'number:text':
      return quoted(textOf(item), bare)
    case 'number:currency-symbol':
      return quoted(textOf(item), bare)
    case 'number:fill-character':
      return '*' + textOf(item).slice(0, 1).padEnd(1)
    case 'number:scientific-number': {
      const interval = numberIn(item, 'number:exponent-interval', 6),
        whole = '0'.repeat(numberIn(item, 'number:min-integer-digits', 30))
      return (
        whole.padStart(Math.max(1, interval), '#') +
        decimals(item) +
        (attribute(item, 'number:forced-exponent-sign') === 'false' ? 'E-' : 'E+') +
        '0'.repeat(Math.max(1, numberIn(item, 'number:min-exponent-digits', 9)))
      )
    }
    case 'number:fraction': {
      const whole = attribute(item, 'number:min-integer-digits'),
        least = numberIn(item, 'number:min-integer-digits', 30),
        fixed = attribute(item, 'number:denominator-value'),
        below = Math.max(1, numberIn(item, 'number:min-denominator-digits', 6))
      return (
        (whole === undefined ? '' : (least === 0 ? '#' : '0'.repeat(least)) + ' ') +
        '?'.repeat(Math.max(1, numberIn(item, 'number:min-numerator-digits', 6))) +
        '/' +
        (fixed !== undefined && /^[1-9]\d{0,5}$/.test(fixed) ? fixed : '?'.repeat(below))
      )
    }
    case 'number:text-content':
      return '@'
    case 'number:year':
      return isLong(item) ? 'yyyy' : 'yy'
    case 'number:month':
      return (isTrue(item, 'number:textual') ? 'mmm' : 'm') + (isLong(item) ? 'm' : '')
    case 'number:day':
      return isLong(item) ? 'dd' : 'd'
    case 'number:day-of-week':
      return isLong(item) ? 'dddd' : 'ddd'
    case 'number:hours':
      return isLong(item) ? 'hh' : 'h'
    case 'number:minutes':
      return isLong(item) ? 'mm' : 'm'
    case 'number:seconds': {
      const places = numberIn(item, 'number:decimal-places', 9)
      return (isLong(item) ? 'ss' : 's') + (places === 0 ? '' : '.' + '0'.repeat(places))
    }
    case 'number:am-pm':
      return 'AM/PM'
    default:
      return undefined
  }
}
const colours: ReadonlyMap<string, string> = new Map([
  ['#000000', 'Black'],
  ['#0000ff', 'Blue'],
  ['#00ffff', 'Cyan'],
  ['#00ff00', 'Green'],
  ['#ff00ff', 'Magenta'],
  ['#ff0000', 'Red'],
  ['#ffffff', 'White'],
  ['#ffff00', 'Yellow'],
])
function ownCode(style: Element): string | undefined {
  if (style.name === 'number:boolean-style') return undefined
  const isMoment = style.name === 'number:date-style' || style.name === 'number:time-style'
  const bare = isMoment ? besideDates : style.name === 'number:percentage-style' ? besideShares : besideNumbers
  let counted = attribute(style, 'number:truncate-on-overflow') !== 'false',
    code = ''
  for (const item of elementsOf(style)) {
    if (item.name === 'style:map' || item.name === 'style:text-properties') continue
    const part =
      item.name === 'number:number' ? numberCode(item, style.name === 'number:number-style') : partCode(item, bare)
    if (part === undefined) return undefined
    if (!counted && ['number:hours', 'number:minutes', 'number:seconds'].includes(item.name)) {
      const places = part.indexOf('.')
      code += places < 0 ? `[${part}]` : `[${part.slice(0, places)}]${part.slice(places)}`
      counted = true
    } else code += part
  }
  if (style.name === 'number:time-style' && !/[hs]/.test(code)) return undefined
  const colour = colours.get(attribute(child(style, 'style:text-properties'), 'fo:color')?.toLowerCase() ?? '')
  return (colour === undefined ? '' : `[${colour}]`) + code
}
const condition = /^value\(\)\s*(<=|>=|!=|<|>|=)\s*(-?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)$/
function fullCode(style: Element, named: (name: string) => Element | undefined): string | undefined {
  const base = ownCode(style),
    maps = childrenOf(style, 'style:map')
  if (base === undefined) return undefined
  if (maps.length === 0) return base
  const parts = maps.map((map) => {
    const [, sign, value] = condition.exec(attribute(map, 'style:condition') ?? '') ?? [],
      target = named(attribute(map, 'style:apply-style-name') ?? ''),
      code = target === undefined || childrenOf(target, 'style:map').length > 0 ? undefined : ownCode(target)
    return sign === undefined || value === undefined || code === undefined
      ? undefined
      : { when: (sign === '!=' ? '<>' : sign) + Number(value), code }
  })
  const [first, second, third] = parts
  if (first === undefined || parts.includes(undefined) || parts.length > 3) return undefined
  const signs = parts.map((part) => part?.when).join(' ')
  if (style.name === 'number:text-style') {
    const by = new Map(parts.map((part) => [part?.when, part?.code])),
      positive = by.get('>0') ?? by.get('>=0'),
      negative = by.get('<0')
    return positive === undefined || negative === undefined
      ? undefined
      : [positive, negative, by.get('=0') ?? positive, base].join(';')
  }
  if (third !== undefined) return undefined
  if (signs === '>=0') return `${first.code};${base}`
  if (signs === '>0 <0' && second !== undefined) return `${first.code};${second.code};${base}`
  if (signs === '<0 >0' && second !== undefined) return `${second.code};${first.code};${base}`
  if (signs === '<0') return `${base};${first.code}`
  return (
    [first, ...(second === undefined ? [] : [second])].map(({ when, code }) => `[${when}]${code}`).join(';') +
    ';' +
    base
  )
}
export class ReadFormats {
  readonly #data = new Map<string, Element>()
  readonly #cells = new Map<string, Element>()
  readonly #known = new Map<string, string | undefined>()
  #missed = false
  constructor(groups: readonly Element[]) {
    for (const group of groups)
      for (const item of elementsOf(group)) {
        const name = attribute(item, 'style:name')
        if (name === undefined) continue
        if (styleTags.has(item.name)) this.#data.set(name, item)
        else if (item.name === 'style:style' && attribute(item, 'style:family') === 'table-cell')
          this.#cells.set(name, item)
      }
  }
  get missed(): boolean {
    return this.#missed
  }
  #dataOf(name: string): string | undefined {
    const seen = new Set<string>()
    for (let next: string | undefined = name; next !== undefined && !seen.has(next);) {
      seen.add(next)
      const cell = this.#cells.get(next),
        data = attribute(cell, 'style:data-style-name')
      if (data !== undefined) return data
      next = attribute(cell, 'style:parent-style-name')
    }
    return undefined
  }
  codeOf(name: string | undefined): string | undefined {
    if (name === undefined) return undefined
    if (this.#known.has(name)) return this.#known.get(name)
    const data = this.#dataOf(name),
      style = data === undefined ? undefined : this.#data.get(data),
      code = style === undefined ? undefined : fullCode(style, (word) => this.#data.get(word)),
      usable = code === undefined || code === '' || code === 'General' || code.length > 255 ? undefined : code
    if (style !== undefined && style.name !== 'number:boolean-style' && (code === undefined || code.length > 255))
      this.#missed = true
    this.#known.set(name, usable)
    return usable
  }
}
