import { oneBy, taking, isRefusal, refuse, type Refusal, ownData } from '@office/core'
import { Schema, Struct } from 'effect'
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
import { ColourInput, colourOf, LineInput, formatForExcel, whyNotFormat, changeFrom } from './style-input.ts'
import type { Located } from './where.ts'
const readFormatRule = ownData(FormatRule)

const Look = taking(
  Struct.map(
    taking({
      bold: Schema.Boolean,
      italic: Schema.Boolean,
      strike: Schema.Boolean,
      underline: Schema.Literals(['none', 'single', 'double']),
      colour: ColourInput.annotate({ description: 'The colour of the text' }),
      fill: ColourInput.annotate({ description: 'The colour behind it' }),
      border: Schema.Union([
        LineInput,
        taking(
          Struct.map(
            taking({ left: LineInput, right: LineInput, top: LineInput, bottom: LineInput }).fields,
            Schema.optional,
          ),
        ),
      ]),
      numberFormat: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(255)),
    }).fields,
    Schema.optional,
  ),
).annotate({ description: 'How a cell looks when the rule holds, such as {"fill":"#FFC7CE","colour":"#9C0006"}' })
const End = Schema.Union([
  Schema.Literals(['min', 'max']),
  taking({ at: Schema.Literals(['num', 'percent', 'percentile']), value: Schema.Finite }),
  taking({ formula: Schema.String }),
]).annotate({
  description: 'min, max, {"at":"num","value":10}, {"at":"percentile","value":50}, or {"formula":"=$B$1"}',
})
const looked = {
  look: Schema.optional(Look),
  stop: Schema.optional(Schema.Boolean).annotate({
    description: 'Say true so that the rules after this one are not tried where it holds',
  }),
} as const
export const RuleInput = oneBy('when', [
  taking({
    when: Schema.Literal('formula'),
    formula: Schema.String.check(Schema.isMinLength(2)).annotate({
      description: 'True or false for the first cell of the range, such as =$B3>$B$7',
    }),
    ...looked,
  }),
  taking({
    when: Schema.Literal('value'),
    is: Schema.Literals(comparisons),
    value: Limit,
    and: Schema.optional(Limit),
    ...looked,
  }),
  taking({
    when: Schema.Literal('text'),
    is: Schema.Literals(['contains', 'notContains', 'beginsWith', 'endsWith']),
    text: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(255)),
    ...looked,
  }),
  taking({
    when: Schema.Literals(['highest', 'lowest']),
    count: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(1000)),
    percent: Schema.optional(Schema.Boolean),
    ...looked,
  }),
  taking({
    when: Schema.Literal('average'),
    is: Schema.Literals(['above', 'below']),
    orEqual: Schema.optional(Schema.Boolean),
    deviations: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(3))),
    ...looked,
  }),
  taking({ when: Schema.Literals(['duplicates', 'unique', 'blanks', 'notBlanks', 'errors', 'noErrors']), ...looked }),
  taking({ when: Schema.Literal('date'), is: Schema.Literals(datePeriods), ...looked }),
  taking({
    when: Schema.Literal('colourScale'),
    stops: Schema.Array(taking({ at: End, colour: ColourInput })).check(Schema.isMinLength(2), Schema.isMaxLength(3)),
  }),
  taking({
    when: Schema.Literal('bar'),
    colour: ColourInput,
    from: Schema.optional(End),
    to: Schema.optional(End),
    valueShown: Schema.optional(Schema.Boolean),
    solid: Schema.optional(Schema.Boolean).annotate({ description: 'One flat colour' }),
    negative: Schema.optional(ColourInput).annotate({ description: 'Bars below zero' }),
    outline: Schema.optional(ColourInput),
    axis: Schema.optional(Schema.Literals(['automatic', 'middle', 'none'])).annotate({ description: 'Line for zero' }),
    fromRight: Schema.optional(Schema.Boolean),
  }),
  taking({
    when: Schema.Literal('icons'),
    icons: Schema.Literals(iconNames),
    from: Schema.optional(Schema.Array(End).check(Schema.isMinLength(3), Schema.isMaxLength(5))).annotate({
      description: 'Where each icon begins, lowest first',
    }),
    reversed: Schema.optional(Schema.Boolean),
    valueShown: Schema.optional(Schema.Boolean),
  }),
])
export type RuleInput = typeof RuleInput.Type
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
}: typeof Look.Type): Readonly<Record<string, unknown>> {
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
    ...(numberFormat === undefined ? {} : { numberFormat: formatForExcel(numberFormat) }),
  }
}
const looseCell = /(?<![\w.$])(?:[a-z]{1,3}\$?\d{1,7}|\$[a-z]{1,3}\d{1,7})(?![\w.(])/i
function stopsFrom(
  { book, at }: Making,
  ends: readonly { readonly end: typeof End.Type; readonly colour?: ColourInput }[],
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
    if ('formula' in end && looseCell.test(end.formula.replace(/"[^"]*"|(?<!')'(?:[^']|'')*'!/g, '')))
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
const evenly = (count: number): readonly (typeof End.Type)[] =>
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
  return readFormatRule({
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
