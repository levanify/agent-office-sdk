import { isRefusal, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { loadFormula } from '../calculator/formula-text.ts'
import { boxIn } from '../model/boxes.ts'
import type { Formula, StoredFormula } from '../model/cell.ts'
import { checkboxText, looksAlike } from '../model/checkbox-state.ts'
import type { SheetId } from '../model/ids.ts'
import { CheckboxValues, type InputRule } from '../model/sheet-parts.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { readSpot } from '../model/address.ts'
import { comparisons, Limit, limitsFor, plainFormula, ruleFormula } from './rule-input.ts'
import type { Located } from './where.ts'

const Title = z.string().max(32).optional()
const CheckboxValue = z.union([z.string().trim().min(1).max(253), z.number(), z.boolean()])
const limited = { is: z.enum(comparisons), value: Limit, and: Limit.optional() } as const
export const Allowed = z.discriminatedUnion('allow', [
  z.strictObject({
    allow: z.literal('checkbox'),
    checked: CheckboxValue.describe('A text, a number, or true or false. Stored in the cell when it is checked'),
    unchecked: CheckboxValue,
  }),
  z.strictObject({
    allow: z.literal('list'),
    from: z
      .union([z.array(z.string().min(1)).min(1), z.string().min(1)])
      .describe(
        'The choices themselves, such as ["Yes","No"], or the cells with them, such as Lists!A2:A9, or a name, or a formula that starts with =',
      ),
    dropdown: z.boolean().optional().describe('Say false for no arrow in the cell'),
  }),
  z.strictObject({ allow: z.enum(['wholeNumber', 'number', 'date', 'time', 'textLength']), ...limited }),
  z.strictObject({
    allow: z.literal('formula'),
    formula: z
      .string()
      .min(2)
      .describe('Must be true for the first cell of the range, such as =COUNTIF($A$2:$A$50,A2)=1'),
  }),
  z.strictObject({ allow: z.literal('anything') }),
])
export type Allowed = z.infer<typeof Allowed>
export const Help = z
  .strictObject({ title: Title, text: z.string().max(255) })
  .describe('Shown next to a cell that is chosen')
export const WhenWrong = z
  .strictObject({
    do: z.enum(['stop', 'warn', 'mention', 'nothing']),
    title: Title,
    text: z.string().max(255).optional(),
  })
  .describe('Stop a wrong input, warn about it, only mention it, or do nothing. And what to say then')
type Wrong = Refusal<'invalid' | 'deleted'>
export type RuleParts = Pick<InputRule, 'kind' | 'compare' | 'dropdown'> & {
  readonly checkbox?: InputRule['checkbox']
  readonly first?: StoredFormula
  readonly second?: StoredFormula
}
const kinds = { wholeNumber: 'whole', number: 'decimal', date: 'date', time: 'time', textLength: 'textLength' } as const
function choices(book: WorkbookReader, at: Located, from: string | readonly string[]): StoredFormula | Wrong {
  if (typeof from === 'string')
    return ruleFormula(
      book,
      at,
      from.startsWith('=') ? from : `=${readSpot(from) === undefined ? from : fixedText(from)}`,
    )
  const text = from.map((c) => c.trim()).join(','),
    comma = from.find((c) => c.includes(','))
  if (comma !== undefined)
    return refuse(
      'invalid',
      `"${comma}" has a comma, and Excel reads that as two choices. Put the choices in cells, and name those cells`,
    )
  return text.length > 255
    ? refuse(
        'invalid',
        `Typed choices may have 255 characters together, and these have ${text.length}. Put the choices in cells, and name those cells`,
      )
    : plainFormula(book, at.sheet, `"${text.replaceAll('"', '""')}"`)
}
function fixedText(address: string): string {
  const at = address.lastIndexOf('!') + 1
  return (
    address.slice(0, at) +
    address
      .slice(at)
      .replace(/\$?([A-Za-z]{1,3})?\$?(\d+)?/g, (all, column: string | undefined, row: string | undefined) =>
        all === '' ? '' : `${column === undefined ? '' : `$${column}`}${row === undefined ? '' : `$${row}`}`,
      )
  )
}
export function rulePartsFrom(book: WorkbookReader, at: Located, rule: Allowed): RuleParts | Wrong {
  const plain = { compare: 'between', dropdown: true } as const
  switch (rule.allow) {
    case 'checkbox': {
      const { checked, unchecked } = rule
      if (looksAlike({ checked, unchecked }) || /[\r\n]/.test(checkboxText(checked) + checkboxText(unchecked)))
        return refuse('invalid', 'Choose two distinct single-line values for this checkbox')
      const first = choices(book, at, [checkboxText(checked), checkboxText(unchecked)])
      return isRefusal(first)
        ? first
        : { ...plain, kind: 'list', first, checkbox: CheckboxValues.parse({ checked, unchecked }) }
    }
    case 'anything':
      return { ...plain, kind: 'none' }
    case 'formula': {
      const first = ruleFormula(book, at, rule.formula.startsWith('=') ? rule.formula : `=${rule.formula}`)
      return isRefusal(first) ? first : { ...plain, kind: 'custom', first }
    }
    case 'list': {
      const first = choices(book, at, rule.from)
      return isRefusal(first) ? first : { kind: 'list', compare: 'between', dropdown: rule.dropdown !== false, first }
    }
    case 'wholeNumber':
    case 'number':
    case 'date':
    case 'time':
    case 'textLength': {
      const text = [rule.value, rule.and].find((v) => typeof v === 'string' && !v.startsWith('='))
      if (text !== undefined)
        return refuse(
          'invalid',
          `${JSON.stringify(text)} is a text. Give a number, a date such as {"kind":"date","date":"2026-12-31"}, or a formula that starts with =`,
        )
      const limits = limitsFor(book, at, rule.is, rule.value, rule.and)
      if (isRefusal(limits)) return limits
      const [first, second] = limits
      return {
        kind: kinds[rule.allow],
        compare: rule.is,
        dropdown: true,
        ...(first === undefined ? {} : { first }),
        ...(second === undefined ? {} : { second }),
      }
    }
  }
}
export function whyNotChoices(
  book: WorkbookReader,
  home: SheetId,
  list: StoredFormula,
  depth = 0,
): Refusal<'not_a_line'> | undefined {
  const formula = loadFormula(list),
    parts = formula.parts.filter((p) => typeof p !== 'string' || p.trim() !== ''),
    [only] = parts
  if (only === undefined || parts.length > 1 || depth > 8) return undefined
  if (typeof only !== 'string')
    return inOneLine(book, home, only)
      ? undefined
      : refuse('not_a_line', 'The choices have to be in a single row or a single column')
  const named = book.names.find(
    (n) => n.name.toLowerCase() === only.trim().toLowerCase() && (n.sheet === undefined || n.sheet === home),
  )
  return named === undefined ? undefined : whyNotChoices(book, named.sheet ?? home, named.means, depth + 1)
}
function inOneLine(book: WorkbookReader, home: SheetId, part: Exclude<Formula['parts'][number], string>): boolean {
  const sheet = book.sheet(part.sheet ?? home),
    box = sheet === undefined ? undefined : boxIn(sheet, part.area)
  return (
    part.lastSheet === undefined &&
    (box === undefined ||
      (box.fromColumn === box.toColumn && part.shape !== 'rows') ||
      (box.fromRow === box.toRow && part.shape !== 'columns'))
  )
}
