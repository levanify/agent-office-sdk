import { element, type Element } from '@office/ooxml'
import { put } from '../model/tree.ts'
import type { Setting, Settings } from './changes.ts'
import { languages, palette, run, runFlags, runFonts, runLanguages, runNumbers, underlines } from './codes.data.ts'
import { borderAt, colourAt, oldColour, oldShadeAt, shadeAt } from './lines-and-colours.ts'

export interface Names {
  readonly fonts: readonly string[]
  readonly styles: ReadonlyMap<number, string>
  readonly reviewers: readonly string[]
}
export interface Mark {
  readonly by: string
  readonly at: string | undefined
}
export interface RunLook {
  readonly look: Element
  readonly special: boolean
  readonly picture: number | undefined
  readonly data: boolean
  readonly symbol: { readonly font: string; readonly letter: string } | undefined
  readonly inserted: Mark | undefined
  readonly deleted: Mark | undefined
}
const flags: ReadonlyMap<number, string> = new Map(runFlags),
  numbers: ReadonlyMap<number, string> = new Map(runNumbers),
  fontsBy: ReadonlyMap<number, string> = new Map(runFonts),
  languagesBy: ReadonlyMap<number, string> = new Map(runLanguages),
  underlinesBy: ReadonlyMap<number, string> = new Map(underlines),
  tags: ReadonlyMap<number, string> = new Map(languages)
const signed: ReadonlySet<string> = new Set(['w:spacing', 'w:position'])
export type Toggled = (code: number) => boolean

export function dateOf(value: number): string | undefined {
  const minute = value & 0x3f,
    hour = (value >> 6) & 0x1f,
    day = (value >> 11) & 0x1f,
    month = (value >> 16) & 0xf,
    year = 1900 + ((value >> 20) & 0x1ff)
  if (day === 0 || month === 0 || month > 12 || hour > 23 || minute > 59) return undefined
  const two = (n: number): string => String(n).padStart(2, '0')
  return `${year}-${two(month)}-${two(day)}T${two(hour)}:${two(minute)}:00Z`
}
class Look {
  #made = element('w:rPr')
  get made(): Element {
    return this.#made
  }
  set(one: Element): void {
    this.#made = put(this.#made, one)
  }
  put(name: string, attributes: Readonly<Record<string, string | number | undefined>>): void {
    this.set(element(name, attributes))
  }
  add(name: string, attribute: string, value: string): void {
    const now = this.#made.children.find((c) => typeof c !== 'string' && c.name === name)
    this.put(name, { ...(now === undefined || typeof now === 'string' ? {} : now.attributes), [attribute]: value })
  }
}
function lookOf(target: Look, { code, value }: Setting, names: Names, styled: Toggled): void {
  const flag = flags.get(code),
    number = numbers.get(code),
    font = fontsBy.get(code),
    language = languagesBy.get(code)
  if (flag !== undefined) {
    const said = value.byte(0)
    if (said === 0x80) return
    const on = said === 0x81 ? !styled(code) : said !== 0
    target.put(flag, on ? {} : { 'w:val': '0' })
  } else if (number !== undefined) {
    target.put(number, { 'w:val': signed.has(number) ? value.short(0) : value.word(0) })
  } else if (font !== undefined) {
    const name = names.fonts[value.word(0)]
    if (name !== undefined && name !== '') target.add('w:rFonts', font, name)
  } else if (language !== undefined) {
    const tag = tags.get(value.word(0))
    if (tag !== undefined) target.add('w:lang', language, tag)
  } else otherLook(target, code, value, names)
}
function otherLook(target: Look, code: number, value: Setting['value'], names: Names): void {
  switch (code) {
    case run.style: {
      const style = names.styles.get(value.word(0))
      if (style !== undefined) target.put('w:rStyle', { 'w:val': style })
      return
    }
    case run.highlight:
      target.put('w:highlight', { 'w:val': palette[value.byte(0)]?.[1] ?? 'none' })
      return
    case run.underline:
      target.add('w:u', 'w:val', underlinesBy.get(value.byte(0)) ?? 'single')
      return
    case run.underlineColour:
      target.add('w:u', 'w:color', colourAt(value, 0))
      return
    case run.colour:
      target.put('w:color', { 'w:val': oldColour(value.byte(0)) })
      return
    case run.trueColour:
      target.put('w:color', { 'w:val': colourAt(value, 0) })
      return
    case run.raised:
      target.put('w:vertAlign', { 'w:val': ['baseline', 'superscript', 'subscript'][value.byte(0)] ?? 'baseline' })
      return
    case run.border:
    case run.trueBorder: {
      const border = borderAt('w:bdr', value)
      if (border !== undefined) target.set(border)
      return
    }
    case run.shade:
    case run.trueShade: {
      const shade = code === run.shade ? oldShadeAt(value) : shadeAt(value)
      if (shade !== undefined) target.set(shade)
    }
  }
}
const last = (settings: Settings, code: number): Setting['value'] | undefined =>
  settings.findLast((one) => one.code === code)?.value
export const characterStyle = (settings: Settings): number | undefined => last(settings, run.style)?.word(0)
const isSet = (settings: Settings, code: number): boolean => (last(settings, code)?.byte(0) ?? 0) !== 0
function markOf(settings: Settings, names: Names, is: number, by: number, at: number): Mark | undefined {
  if (!isSet(settings, is)) return undefined
  const who = last(settings, by)?.word(0),
    when = last(settings, at)?.long(0)
  return {
    by: (who === undefined ? undefined : names.reviewers[who]) ?? 'Unknown',
    at: when === undefined ? undefined : dateOf(when),
  }
}
export function runProperties(settings: Settings, names: Names, styled: Toggled = () => false): Element {
  const target = new Look(),
    from = settings.findLastIndex((one) => one.code === run.plain),
    said =
      from < 0
        ? settings
        : [...settings.slice(0, from).filter((one) => one.code === run.style), ...settings.slice(from + 1)]
  for (const one of said) lookOf(target, one, names, styled)
  return target.made
}
export function runLook(settings: Settings, names: Names, styled: Toggled): RunLook {
  const symbol = last(settings, run.symbol)
  return {
    look: runProperties(settings, names, styled),
    special: isSet(settings, run.special) || symbol !== undefined,
    picture: last(settings, run.picture)?.long(0),
    data: isSet(settings, run.data) || isSet(settings, run.object),
    symbol:
      symbol === undefined
        ? undefined
        : {
            font: names.fonts[symbol.word(0)] ?? 'Symbol',
            letter: symbol.word(2).toString(16).padStart(4, '0').toUpperCase(),
          },
    inserted: markOf(settings, names, run.inserted, run.insertedBy, run.insertedAt),
    deleted: markOf(settings, names, run.deleted, run.deletedBy, run.deletedAt),
  }
}
