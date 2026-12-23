import { attribute, child, type Element } from '@office/ooxml'
import { readRun, type PartialRun } from '../../model/run-format.ts'
import type { Theme } from '../../model/theme.ts'
import { switchOf, twips, valueOf } from '../../model/tree.ts'
import { languages, palette, run, runFlags, underlines } from '../codes.data.ts'
import { code, codeWord, four, two, type Codes } from './bytes.ts'
import { colourCodes, nearestColour, newLine, oldLine, shadeCodes, shadeOf } from './line-codes.ts'

export class NameTable {
  readonly #numbers = new Map<string, number>()
  constructor(first: readonly string[]) {
    for (const name of first) this.of(name)
  }
  of(name: string): number {
    const known = this.#numbers.get(name)
    if (known !== undefined) return known
    this.#numbers.set(name, this.#numbers.size)
    return this.#numbers.size - 1
  }
  get names(): readonly string[] {
    return [...this.#numbers.keys()]
  }
}
export interface Naming {
  readonly theme: Theme
  readonly fonts: NameTable
  readonly reviewers: NameTable
  readonly styleNumber: (id: string | undefined) => number | undefined
}
const inFormat: ReadonlyMap<string, keyof PartialRun> = new Map<string, keyof PartialRun>([
    ['w:b', 'bold'],
    ['w:i', 'italic'],
    ['w:caps', 'caps'],
    ['w:smallCaps', 'smallCaps'],
    ['w:strike', 'strike'],
    ['w:dstrike', 'doubleStrike'],
    ['w:vanish', 'hidden'],
    ['w:rtl', 'rightToLeft'],
  ]),
  languageCodes = [
    ['w:val', [0x486d, 0x4873]],
    ['w:eastAsia', [0x486e, 0x4874]],
    ['w:bidi', [0x485f]],
  ] as const,
  half = (points: number): number => Math.round(points * 2)
const languageNumber = (tag: string | undefined): number | undefined =>
  tag === undefined
    ? undefined
    : (languages.find(([, name]) => name === tag) ??
        languages.find(([, name]) => name.slice(0, 2) === tag.slice(0, 2)))?.[0]
export function formatCodes(look: PartialRun, { fonts }: Naming): Codes {
  const out: number[] = [],
    say = (codes: Codes): void => {
      out.push(...codes)
    }
  for (const [number, name] of runFlags) {
    const key = inFormat.get(name),
      on = key === undefined ? undefined : look[key]
    if (typeof on === 'boolean') say(code(number, on ? 1 : 0))
  }
  if (look.font !== undefined) for (const number of [0x4a4f, 0x4a51]) say(codeWord(number, fonts.of(look.font)))
  if (look.eastAsianFont !== undefined) say(codeWord(0x4a50, fonts.of(look.eastAsianFont)))
  if (look.complexFont !== undefined) say(codeWord(0x4a5e, fonts.of(look.complexFont)))
  if (look.size !== undefined) say(codeWord(0x4a43, half(look.size)))
  if (look.position !== undefined) say(codeWord(0x4845, half(look.position)))
  if (look.spacing !== undefined) say(codeWord(0x8840, twips(look.spacing)))
  if (look.stretch !== undefined) say(codeWord(0x4852, Math.max(1, Math.min(600, Math.round(look.stretch * 100)))))
  if (look.kerning !== undefined) say(codeWord(0x484b, half(look.kerning)))
  if ('underline' in look) {
    const kind = underlines.find(([, name]) => name === (look.underline ?? 'none'))?.[0] ?? 1
    say(code(run.underline, kind))
    if (look.underlineColour !== undefined) say(code(run.underlineColour, ...colourCodes(look.underlineColour)))
  }
  if ('colour' in look) {
    say(code(run.colour, nearestColour(look.colour)))
    say(code(run.trueColour, ...colourCodes(look.colour)))
  }
  if ('highlight' in look)
    say(
      code(
        run.highlight,
        Math.max(
          0,
          palette.findIndex(([hex]) => `#${hex}` === look.highlight),
        ),
      ),
    )
  if ('raised' in look) say(code(run.raised, look.raised === undefined ? 0 : look.raised === 'superscript' ? 1 : 2))
  if ('box' in look) {
    say(code(run.border, ...oldLine(look.box)))
    say(code(run.trueBorder, ...newLine(look.box)))
  }
  if ('fill' in look) {
    const shade = shadeCodes(look.fill)
    say(code(run.shade, ...shade.old))
    say(code(run.trueShade, ...shade.now))
  }
  return out
}
export function runCodes(properties: Element | undefined, names: Naming): Codes {
  if (properties === undefined) return []
  const look = readRun(names.theme, properties),
    style = names.styleNumber(valueOf(properties, 'w:rStyle')),
    language = child(properties, 'w:lang'),
    complexSize = Number(valueOf(properties, 'w:szCs')),
    shade = shadeOf(names.theme, child(properties, 'w:shd')),
    { fill: _, ...rest } = look
  return [
    ...(style === undefined ? [] : codeWord(run.style, style)),
    ...formatCodes(rest, names),
    ...runFlags.flatMap(([number, name]) => {
      const on = inFormat.has(name) ? undefined : switchOf(properties, name)
      return on === undefined ? [] : code(number, on ? 1 : 0)
    }),
    ...(complexSize > 0 ? codeWord(0x4a61, complexSize) : []),
    ...(shade === undefined ? [] : [...code(run.shade, ...shade.old), ...code(run.trueShade, ...shade.now)]),
    ...languageCodes.flatMap(([name, numbers]) => {
      const number = languageNumber(attribute(language, name))
      return number === undefined ? [] : numbers.flatMap((one) => codeWord(one, number))
    }),
  ]
}
export function dateCodes(text: string | undefined): Codes {
  const [, year = '0', month = '0', day = '0', hour = '0', minute = '0'] =
      /^(\d{4})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d))?/.exec(text ?? '') ?? [],
    from = Number(year) - 1900
  return from < 0 || from > 511
    ? [0, 0, 0, 0]
    : four(Number(minute) | (Number(hour) << 6) | (Number(day) << 11) | (Number(month) << 16) | (from << 20))
}
export function trackedCodes(kind: 'inserted' | 'deleted', change: Element, { reviewers }: Naming): Codes {
  const by = two(reviewers.of(attribute(change, 'w:author') ?? 'Unknown')),
    at = dateCodes(attribute(change, 'w:date'))
  return kind === 'inserted'
    ? [...code(run.inserted, 1), ...code(run.insertedBy, ...by), ...code(run.insertedAt, ...at)]
    : [...code(run.deleted, 1), ...code(run.deletedBy, ...by), ...code(run.deletedAt, ...at)]
}
