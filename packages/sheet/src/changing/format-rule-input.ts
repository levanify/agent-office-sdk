import { isRefusal, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { columnLetters } from '../model/address.ts'
import type { RuleId } from '../model/ids.ts'
import { FormatRule } from '../model/sheet-parts.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import {
  datePeriods,
  iconNames,
  periodFormulas,
  stateFormulas,
  stateKinds,
  textFormulas,
  textKinds,
} from './format-rule-words.data.ts'
import { comparisons, Limit, limitFormula, limitsFor, plainFormula, ruleFormula } from './rule-input.ts'
import { ColourInput, colourOf, LineInput, whyNotFormat, changeFrom } from './style-input.ts'
import type { Located } from './where.ts'

const Look = z
  .strictObject({
    bold: z.boolean(),
    italic: z.boolean(),
    strike: z.boolean(),
    underline: z.enum(['none', 'single', 'double']),
    colour: ColourInput.describe('The colour of the text'),
    fill: ColourInput.describe('The colour behind it'),
    border: z.union([
      LineInput,
      z.strictObject({ left: LineInput, right: LineInput, top: LineInput, bottom: LineInput }).partial(),
    ]),
    numberFormat: z.string().min(1).max(255),
  })
  .partial()
  .describe('How a cell looks when the rule holds, such as {"fill":"#FFC7CE","colour":"#9C0006"}')
const End = z
  .union([
    z.enum(['min', 'max']),
    z.strictObject({ at: z.enum(['num', 'percent', 'percentile']), value: z.number() }),
    z.strictObject({ formula: z.string() }),
  ])
  .describe('min, max, {"at":"num","value":10}, {"at":"percentile","value":50}, or {"formula":"=$B$1"}')
const looked = {
  look: Look.optional(),
  stop: z.boolean().optional().describe('Say true so that the rules after this one are not tried where it holds'),
} as const
export const RuleInput = z.discriminatedUnion('when', [
  z.strictObject({
    when: z.literal('formula'),
    formula: z.string().min(2).describe('True or false for the first cell of the range, such as =$B3>$B$7'),
    ...looked,
  }),
  z.strictObject({ when: z.literal('value'), is: z.enum(comparisons), value: Limit, and: Limit.optional(), ...looked }),
  z.strictObject({
    when: z.literal('text'),
    is: z.enum(['contains', 'notContains', 'beginsWith', 'endsWith']),
    text: z.string().min(1).max(255),
    ...looked,
  }),
  z.strictObject({
    when: z.enum(['highest', 'lowest']),
    count: z.int().min(1).max(1000),
    percent: z.boolean().optional(),
    ...looked,
  }),
  z.strictObject({
    when: z.literal('average'),
    is: z.enum(['above', 'below']),
    orEqual: z.boolean().optional(),
    deviations: z.int().min(1).max(3).optional(),
    ...looked,
  }),
  z.strictObject({ when: z.enum(['duplicates', 'unique', 'blanks', 'notBlanks', 'errors', 'noErrors']), ...looked }),
  z.strictObject({ when: z.literal('date'), is: z.enum(datePeriods), ...looked }),
  z.strictObject({
    when: z.literal('colourScale'),
    stops: z
      .array(z.strictObject({ at: End, colour: ColourInput }))
      .min(2)
      .max(3),
  }),
  z.strictObject({
    when: z.literal('bar'),
    colour: ColourInput,
    from: End.optional(),
    to: End.optional(),
    valueShown: z.boolean().optional(),
    solid: z.boolean().optional().describe('Say true for one flat colour instead of a fade'),
    negative: ColourInput.optional().describe('The colour of bars below zero. Left out, they have the same colour'),
    outline: ColourInput.optional(),
    axis: z.enum(['automatic', 'middle', 'none']).optional().describe('Where the line for zero stands'),
    fromRight: z.boolean().optional(),
  }),
  z.strictObject({
    when: z.literal('icons'),
    icons: z.enum(iconNames),
    from: z.array(End).min(3).max(5).optional().describe('Where each icon begins, lowest first'),
    reversed: z.boolean().optional(),
    valueShown: z.boolean().optional(),
  }),
])
export type RuleInput = z.infer<typeof RuleInput>
type Wrong = Refusal<'invalid' | 'deleted'>
type Stops = FormatRule['stops']
export interface Making {
  readonly book: WorkbookReader
  readonly at: Located
  readonly id: RuleId
  readonly priority: number
}

function lookOf({
  bold,
  italic,
  strike,
  underline,
  colour,
  fill,
  border,
  numberFormat,
}: z.infer<typeof Look>): Readonly<Record<string, unknown>> {
  const font = { bold, italic, strike, underline },
    some = Object.values(font).some((v) => v !== undefined),
    sided = typeof border === 'object' && border !== null && !('kind' in border),
    lines = border === undefined ? undefined : changeFrom({ borders: sided ? border : { all: border } }).borders
  return {
    ...(some ? { font } : {}),
    ...(colour === undefined ? {} : { fontColour: colourOf(colour) }),
    ...(fill === undefined ? {} : { fill: { pattern: 'solid', colour: colourOf(fill) } }),
    ...(lines === undefined
      ? {}
      : { borders: { left: lines.left, right: lines.right, top: lines.top, bottom: lines.bottom } }),
    ...(numberFormat === undefined ? {} : { numberFormat }),
  }
}
const looseCell = /(?<![\w.$])(?:[a-z]{1,3}\$?\d{1,7}|\$[a-z]{1,3}\d{1,7})(?![\w.(])/i
function stopsFrom(
  { book, at }: Making,
  ends: readonly { readonly end: z.infer<typeof End>; readonly colour?: ColourInput }[],
): Stops | Wrong {
  const found: Stops[number][] = []
  for (const { end, colour } of ends) {
    const tint = colour === undefined ? {} : { colour: colourOf(colour) }
    if (typeof end === 'string') {
      found.push({ at: end, ...tint })
      continue
    }
    if ('at' in end && end.at !== 'num' && (end.value < 0 || end.value > 100))
      return refuse('invalid', `${end.at} goes from 0 to 100`)
    const value = 'formula' in end ? ruleFormula(book, at, end.formula) : limitFormula(book, at, end.value)
    if (isRefusal(value)) return value
    if ('formula' in end && looseCell.test(end.formula.replace(/"[^"]*"|'(?:[^']|'')*'!/g, '')))
      return refuse(
        'invalid',
        `A colour scale, bar or icon uses one limit for all cells, so write ${end.formula} with a $ sign before each letter and number of a cell, such as =$B$1`,
      )
    found.push({ at: 'at' in end ? end.at : 'formula', value, ...tint })
  }
  return found
}
function barFrom({
  solid,
  negative,
  outline,
  axis,
  fromRight,
}: Extract<RuleInput, { readonly when: 'bar' }>): FormatRule['bar'] {
  const bar = {
    ...(solid === true ? { solid } : {}),
    ...(negative === undefined ? {} : { negative: colourOf(negative) }),
    ...(outline === undefined ? {} : { outline: colourOf(outline) }),
    ...(axis === undefined || axis === 'automatic' ? {} : { axis }),
    ...(fromRight === true ? { fromRight } : {}),
  }
  return Object.keys(bar).length === 0 ? undefined : bar
}
const evenly = (count: number): readonly z.infer<typeof End>[] =>
  Array.from({ length: count }, (_, i) => ({
    at: 'percent' as const,
    value: count === 3 ? ([0, 33, 67][i] ?? 0) : (i * 100) / count,
  }))

function about(making: Making, rule: RuleInput): Readonly<Record<string, unknown>> | Wrong {
  const { book, at } = making,
    corner = `${columnLetters(at.box.fromColumn)}${at.box.fromRow}`
  const worked = (text: string, word = ''): Readonly<Record<string, unknown>> | Wrong => {
    const formula = plainFormula(
      book,
      at.sheet,
      text.replace(/[@#]/g, (mark) => (mark === '@' ? corner : `"${word.replaceAll('"', '""')}"`)),
    )
    return isRefusal(formula) ? formula : { formulas: [formula] }
  }
  const joined = (
    kind: string,
    more: Readonly<Record<string, unknown>>,
    formulas: Readonly<Record<string, unknown>> | Wrong = {},
  ): Readonly<Record<string, unknown>> | Wrong => (isRefusal(formulas) ? formulas : { kind, ...more, ...formulas })
  const stopped = (
    kind: string,
    more: Readonly<Record<string, unknown>>,
    stops: Stops | Wrong,
  ): Readonly<Record<string, unknown>> | Wrong => (isRefusal(stops) ? stops : { kind, ...more, stops })
  switch (rule.when) {
    case 'formula': {
      const formula = ruleFormula(book, at, rule.formula.startsWith('=') ? rule.formula : `=${rule.formula}`)
      return isRefusal(formula) ? formula : { kind: 'expression', formulas: [formula] }
    }
    case 'value': {
      const formulas = limitsFor(book, at, rule.is, rule.value, rule.and)
      return isRefusal(formulas) ? formulas : { kind: 'cellIs', compare: rule.is, formulas }
    }
    case 'text':
      return joined(
        textKinds[rule.is],
        {
          text: rule.text,
          compare: rule.is === 'contains' ? 'containsText' : rule.is === 'notContains' ? 'notContains' : rule.is,
        },
        worked(textFormulas[rule.is], rule.text),
      )
    case 'highest':
    case 'lowest':
      return rule.percent === true && rule.count > 100
        ? refuse('invalid', 'A share goes up to 100 percent')
        : {
            kind: 'top10',
            rank: rule.count,
            percent: rule.percent === true ? true : undefined,
            bottom: rule.when === 'lowest' ? true : undefined,
          }
    case 'average':
      return {
        kind: 'aboveAverage',
        below: rule.is === 'below' ? true : undefined,
        equalAverage: rule.orEqual === true ? true : undefined,
        deviations: rule.deviations,
      }
    case 'duplicates':
    case 'unique':
      return { kind: stateKinds[rule.when] }
    case 'blanks':
    case 'notBlanks':
    case 'errors':
    case 'noErrors':
      return joined(stateKinds[rule.when], {}, worked(stateFormulas[rule.when]))
    case 'date':
      return joined('timePeriod', { period: rule.is }, worked(periodFormulas[rule.is]))
    case 'colourScale':
      return stopped(
        'colorScale',
        {},
        stopsFrom(
          making,
          rule.stops.map((s) => ({ end: s.at, colour: s.colour })),
        ),
      )
    case 'bar':
      return stopped(
        'dataBar',
        { signedBar: true, bar: barFrom(rule), valueShown: rule.valueShown === false ? false : undefined },
        stopsFrom(making, [{ end: rule.from ?? 'min', colour: rule.colour }, { end: rule.to ?? 'max' }]),
      )
    case 'icons': {
      const count = Number(rule.icons.slice(0, 1)),
        from = rule.from ?? evenly(count)
      return from.length !== count
        ? refuse('invalid', `${rule.icons} has ${count} icons, so "from" needs ${count} places`)
        : stopped(
            'iconSet',
            {
              icons: rule.icons,
              reversed: rule.reversed === true ? true : undefined,
              valueShown: rule.valueShown === false ? false : undefined,
            },
            stopsFrom(
              making,
              from.map((end) => ({ end })),
            ),
          )
    }
  }
}
export const hasNoLook: ReadonlySet<FormatRule['kind']> = new Set(['colorScale', 'dataBar', 'iconSet'])
export const lookMissing = (): Refusal<'invalid'> =>
  refuse('invalid', 'Say in "look" what the rule changes, such as {"fill":"#FFC7CE"}')
export function ruleFrom(making: Making, rule: RuleInput): FormatRule | Wrong {
  const parts = about(making, rule),
    look = 'look' in rule ? rule.look : undefined,
    wrong = look?.numberFormat === undefined ? undefined : whyNotFormat(look.numberFormat)
  if (isRefusal(parts)) return parts
  if (wrong !== undefined) return wrong
  if (look !== undefined && Object.values(look).every((v) => v === undefined)) return lookMissing()
  return FormatRule.parse({
    formulas: [],
    stops: [],
    ...parts,
    id: making.id,
    areas: [making.at.area],
    priority: making.priority,
    stop: 'stop' in rule && rule.stop === true,
    ...(look === undefined ? {} : { style: lookOf(look) }),
  })
}
