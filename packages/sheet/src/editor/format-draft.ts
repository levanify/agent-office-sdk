import type { StoredFormula } from '../model/cell.ts'
import type { FormatRule } from '../model/sheet-parts.ts'
import type { Colour } from '../model/style.ts'
import { themeNames, type ColourInput, type LineInput } from '../changing/style-input.ts'
import { stateKinds, textKinds } from '../changing/format-rule-words.data.ts'
import { formulaSaid, limitSaid, shownFormula, shownLimit, type RuleGround, type Said } from './rule-limits.ts'
import type { Reading } from '../changing/typed-text.ts'

type Ink = ColourInput
export interface RuleLook {
  readonly bold?: boolean
  readonly italic?: boolean
  readonly strike?: boolean
  readonly underline?: 'none' | 'single' | 'double'
  readonly colour?: Ink
  readonly fill?: Ink
  readonly border?: typeof LineInput.Type
  readonly numberFormat?: string
}
export type EndKind = 'min' | 'max' | 'num' | 'percent' | 'percentile' | 'formula'
export interface StopDraft {
  readonly at: EndKind
  readonly value: string
  readonly colour: Ink
}
export type When =
  | 'value'
  | 'text'
  | 'date'
  | 'formula'
  | 'highest'
  | 'lowest'
  | 'average'
  | 'duplicates'
  | 'unique'
  | 'blanks'
  | 'notBlanks'
  | 'errors'
  | 'noErrors'
  | 'colourScale'
  | 'bar'
  | 'icons'
export interface FormatDraft {
  readonly when: When
  readonly compare: string
  readonly textIs: string
  readonly period: string
  readonly average: 'above' | 'below' | 'aboveEqual' | 'belowEqual'
  readonly deviations: string
  readonly value: string
  readonly and: string
  readonly text: string
  readonly formula: string
  readonly count: string
  readonly percent: boolean
  readonly stops: readonly StopDraft[]
  readonly icons: string
  readonly reversed: boolean
  readonly valueShown: boolean
  readonly look: RuleLook
  readonly lookTouched: boolean
  readonly lookWhole: boolean
  readonly stop: boolean
}
export const hasLook = (when: When): boolean => when !== 'colourScale' && when !== 'bar' && when !== 'icons'
export const twoLimits = (compare: string): boolean => compare === 'between' || compare === 'notBetween'
export function startStops(when: When, icons: string): readonly StopDraft[] {
  if (when === 'colourScale')
    return [
      { at: 'min', value: '', colour: '#F8696B' },
      { at: 'percentile', value: '50', colour: '#FFEB84' },
      { at: 'max', value: '', colour: '#63BE7B' },
    ]
  if (when === 'bar')
    return [
      { at: 'min', value: '', colour: '#638EC6' },
      { at: 'max', value: '', colour: '#638EC6' },
    ]
  const count = Number(icons.slice(0, 1))
  return Array.from({ length: count }, (_, i) => ({
    at: 'percent' as const,
    value: String(count === 3 ? ([0, 33, 67][i] ?? 0) : (i * 100) / count),
    colour: '#000000',
  }))
}
export const newDraft: Readonly<FormatDraft> = {
  when: 'value',
  compare: 'greaterThan',
  textIs: 'contains',
  period: 'last7Days',
  average: 'above',
  deviations: '',
  value: '',
  and: '',
  text: '',
  formula: '',
  count: '10',
  percent: false,
  stops: [],
  icons: '3TrafficLights1',
  reversed: false,
  valueShown: true,
  look: { fill: '#FFC7CE', colour: '#9C0006' },
  lookTouched: true,
  lookWhole: true,
  stop: false,
}

function inkSaid(colour: Colour | undefined): Ink | undefined {
  if (colour === undefined || 'auto' in colour || 'indexed' in colour) return undefined
  if ('rgb' in colour) return colour.rgb
  const theme = themeNames[colour.theme]
  return theme === undefined
    ? undefined
    : {
        theme,
        ...(colour.tint === undefined || colour.tint === 0
          ? {}
          : colour.tint > 0
            ? { lighter: colour.tint }
            : { darker: Math.abs(colour.tint) }),
      }
}
function lookSaid({ style }: FormatRule): { readonly look: RuleLook; readonly whole: boolean } {
  if (style === undefined) return { look: {}, whole: true }
  const { font, fontColour, fill, borders, numberFormat } = style,
    colour = inkSaid(fontColour),
    back = inkSaid(fill?.pattern === 'solid' ? (fill.colour ?? fill.back) : fill?.back),
    sides = [borders?.left, borders?.right, borders?.top, borders?.bottom],
    [side] = sides,
    same = sides.every((s) => JSON.stringify(s) === JSON.stringify(side)),
    line = same && side !== undefined ? inkSaid(side.colour) : undefined
  const { name, size, raised, underline, ...plain } = font ?? {},
    under = underline === 'none' || underline === 'single' || underline === 'double' ? underline : undefined
  return {
    look: {
      ...(plain.bold === undefined ? {} : { bold: plain.bold }),
      ...(plain.italic === undefined ? {} : { italic: plain.italic }),
      ...(plain.strike === undefined ? {} : { strike: plain.strike }),
      ...(under === undefined ? {} : { underline: under }),
      ...(colour === undefined ? {} : { colour }),
      ...(back === undefined ? {} : { fill: back }),
      ...(side === undefined || !same
        ? {}
        : { border: { kind: side.kind, ...(line === undefined ? {} : { colour: line }) } }),
      ...(numberFormat === undefined ? {} : { numberFormat }),
    },
    whole:
      name === undefined &&
      size === undefined &&
      raised === undefined &&
      (underline === undefined || under !== undefined) &&
      (fontColour === undefined) === (colour === undefined) &&
      (fill === undefined) === (back === undefined) &&
      same,
  }
}
const keyOf = <Key extends string>(list: Readonly<Record<Key, string>>, kind: string): Key | undefined => {
  for (const key in list) if (list[key] === kind) return key
  return undefined
}
export function draftOf(ground: RuleGround, rule: FormatRule): FormatDraft {
  const { look, whole } = lookSaid(rule),
    [first, second] = rule.formulas,
    limit = (stored: StoredFormula | undefined): string => shownLimit(ground, stored),
    textIs = keyOf(textKinds, rule.kind),
    state = keyOf(stateKinds, rule.kind)
  const base: FormatDraft = {
    ...newDraft,
    look,
    lookTouched: false,
    lookWhole: whole,
    stop: rule.stop,
    icons: rule.icons ?? '3TrafficLights1',
    reversed: rule.reversed === true,
    valueShown: rule.valueShown !== false,
    stops: rule.stops.map((s) => ({
      at: s.at,
      value: s.at === 'formula' ? shownFormula(ground, s.value) : limit(s.value),
      colour: inkSaid(s.colour) ?? '#638EC6',
    })),
  }
  if (textIs !== undefined) return { ...base, when: 'text', textIs, text: rule.text ?? '' }
  if (state !== undefined) return { ...base, when: state }
  switch (rule.kind) {
    case 'cellIs':
      return { ...base, when: 'value', compare: rule.compare ?? 'equal', value: limit(first), and: limit(second) }
    case 'top10':
      return {
        ...base,
        when: rule.bottom === true ? 'lowest' : 'highest',
        count: String(rule.rank ?? 10),
        percent: rule.percent === true,
      }
    case 'aboveAverage':
      return {
        ...base,
        when: 'average',
        average: `${rule.below === true ? 'below' : 'above'}${rule.equalAverage === true ? ('Equal' as const) : ('' as const)}`,
        deviations: rule.deviations === undefined ? '' : String(rule.deviations),
      }
    case 'timePeriod':
      return { ...base, when: 'date', period: rule.period ?? 'today' }
    case 'colorScale':
      return { ...base, when: 'colourScale' }
    case 'dataBar':
      return { ...base, when: 'bar' }
    case 'iconSet':
      return { ...base, when: 'icons' }
    case 'expression':
    case 'containsText':
    case 'notContainsText':
    case 'beginsWith':
    case 'endsWith':
    case 'containsBlanks':
    case 'notContainsBlanks':
    case 'containsErrors':
    case 'notContainsErrors':
    case 'duplicateValues':
    case 'uniqueValues':
      return { ...base, when: 'formula', formula: shownFormula(ground, first) }
  }
}
type Input = Readonly<Record<string, unknown>>
function endSaid({ at, value }: StopDraft, reading: Reading): Said<unknown> {
  if (at === 'min' || at === 'max') return { ok: at }
  if (at === 'formula') {
    const said = formulaSaid(value)
    return 'wrong' in said ? said : { ok: { formula: said.ok } }
  }
  const said = limitSaid(value, reading, true)
  if ('wrong' in said) return said
  return typeof said.ok === 'number' ? { ok: { at, value: said.ok } } : { ok: { formula: said.ok } }
}
function stopsSaid(draft: FormatDraft, reading: Reading): Said<readonly unknown[]> {
  const ends: unknown[] = []
  for (const stop of draft.stops) {
    const said = endSaid(stop, reading)
    if ('wrong' in said) return said
    ends.push(said.ok)
  }
  return { ok: ends }
}
export function ruleSaid(draft: FormatDraft, reading: Reading): Said<Input> {
  const { when, look } = draft,
    some = Object.keys(look).length > 0,
    looked: Input = { ...(draft.lookTouched && some ? { look } : {}), ...(draft.stop ? { stop: true } : {}) },
    count = Number(draft.count),
    deviations = Number(draft.deviations)
  if (draft.lookTouched && hasLook(when) && !some) return { wrong: 'Choose how the cells look when the rule holds' }
  switch (when) {
    case 'value': {
      const first = limitSaid(draft.value, reading, false),
        second = twoLimits(draft.compare) ? limitSaid(draft.and, reading, false) : undefined
      if ('wrong' in first) return first
      return second === undefined
        ? { ok: { when, is: draft.compare, value: first.ok, ...looked } }
        : 'wrong' in second
          ? second
          : { ok: { when, is: draft.compare, value: first.ok, and: second.ok, ...looked } }
    }
    case 'text':
      return draft.text === ''
        ? { wrong: 'Write the text to look for' }
        : { ok: { when, is: draft.textIs, text: draft.text, ...looked } }
    case 'formula': {
      const said = formulaSaid(draft.formula)
      return 'wrong' in said ? said : { ok: { when, formula: said.ok, ...looked } }
    }
    case 'highest':
    case 'lowest':
      return Number.isInteger(count) && count >= 1 && count <= (draft.percent ? 100 : 1000)
        ? { ok: { when, count, percent: draft.percent, ...looked } }
        : { wrong: draft.percent ? 'Write a share from 1 to 100' : 'Write how many cells, from 1 to 1000' }
    case 'average':
      return draft.deviations.trim() !== '' && ![1, 2, 3].includes(deviations)
        ? { wrong: 'Standard deviations go from 1 to 3' }
        : {
            ok: {
              when,
              is: draft.average.startsWith('below') ? 'below' : 'above',
              ...(draft.average.endsWith('Equal') ? { orEqual: true } : {}),
              ...(draft.deviations.trim() === '' ? {} : { deviations }),
              ...looked,
            },
          }
    case 'date':
      return { ok: { when, is: draft.period, ...looked } }
    case 'duplicates':
    case 'unique':
    case 'blanks':
    case 'notBlanks':
    case 'errors':
    case 'noErrors':
      return { ok: { when, ...looked } }
    case 'colourScale': {
      const ends = stopsSaid(draft, reading)
      return 'wrong' in ends
        ? ends
        : { ok: { when, stops: draft.stops.map((s, i) => ({ at: ends.ok[i], colour: s.colour })) } }
    }
    case 'bar': {
      const ends = stopsSaid(draft, reading)
      return 'wrong' in ends
        ? ends
        : {
            ok: {
              when,
              colour: draft.stops[0]?.colour ?? '#638EC6',
              from: ends.ok[0],
              to: ends.ok[1],
              valueShown: draft.valueShown,
            },
          }
    }
    case 'icons': {
      const ends = stopsSaid(draft, reading)
      return 'wrong' in ends
        ? ends
        : { ok: { when, icons: draft.icons, from: ends.ok, reversed: draft.reversed, valueShown: draft.valueShown } }
    }
  }
}
