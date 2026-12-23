import { isRefusal, namesInShort } from '@office/core'
import { NumberFormats } from '@office/draw'
import { quotedSheet, writeBox, type Box } from '../model/address.ts'
import { boxIn, contains, meet } from '../model/boxes.ts'
import { shownValue, type Formula, type Scalar, type StoredFormula } from '../model/cell.ts'
import { checkboxState, checkboxText } from '../model/checkbox-state.ts'
import type { ColumnKey, RowKey } from '../model/ids.ts'
import type { InputRule } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { numberIn } from '../values/typed-number.ts'
import { calculatorOf } from './calculate.ts'
import type { Cells } from './cells.ts'
import { FormulaAnswers } from './formula-answers.ts'
import { boxOfReference } from './formula-reference.ts'
import { loadFormula, moveFormula, readFormula, referencesIn, writeFormula } from './formula-text.ts'
import {
  combined,
  comparisonWords,
  fitsLimits,
  membership,
  ruleKindWords,
  truthOf,
  type Verdict,
} from './validation-formulas.ts'

export interface RuleSpot {
  readonly row: number
  readonly column: number
}
export interface Judged {
  readonly kind: 'stop' | 'warning' | 'information'
  readonly message: string
}
export type Offered = { readonly value: Scalar } | { readonly formula: string }
const mostChoices = 1_000
export const boxOf = ({ row, column }: RuleSpot): Box => ({
  fromRow: row,
  toRow: row,
  fromColumn: column,
  toColumn: column,
})
export const ruleAt = (sheet: SheetReader, spot: RuleSpot): InputRule | undefined =>
  sheet.parts.inputRules.find((rule) =>
    rule.areas.some((area) => {
      const box = boxIn(sheet, area)
      return box !== undefined && contains(box, boxOf(spot))
    }),
  )

const constant = (stored: StoredFormula): string => stored.text.trim().replace(/^=/, '')
const isNumber = (text: string): boolean => text !== '' && Number.isFinite(Number(text))
const plainText = (stored: StoredFormula): string | undefined =>
  /^"((?:[^"]|"")*)"$/.exec(constant(stored))?.[1]?.replaceAll('""', '"')
export const isPlain = (stored: StoredFormula): boolean => isNumber(constant(stored)) || plainText(stored) !== undefined
const quoted = (text: string): string => `"${text.replaceAll('"', '""')}"`
const shownScalar = (value: Scalar): string =>
  typeof value === 'boolean'
    ? String(value).toUpperCase()
    : typeof value === 'object'
      ? (value?.error ?? '')
      : String(value)

export class InputRules {
  readonly #book: WorkbookReader
  readonly #sheet: SheetReader
  readonly #answers: FormulaAnswers
  readonly #trial: Cells | undefined
  constructor(book: WorkbookReader, sheet: SheetReader, trial?: Cells) {
    this.#book = book
    this.#sheet = sheet
    this.#answers = new FormulaAnswers(book)
    this.#trial = trial
  }
  #value(sheet: SheetReader, row: RowKey, column: ColumnKey): Scalar {
    const node = this.#trial?.keyed(sheet.id, row, column, false)
    return node === undefined ? shownValue(sheet.cell(row, column)) : node.value
  }

  choices(rule: InputRule, spot: RuleSpot): readonly string[] | undefined {
    if (rule.kind !== 'list' || rule.first === undefined) return undefined
    const typed = plainText(rule.first),
      formats = new NumberFormats({ date1904: this.#book.calculation.date1904 })
    if (typed !== undefined)
      return typed
        .split(',')
        .map((t) => t.trim())
        .filter((t) => t !== '')
    const list = this.#formulaAt(rule, rule.first, spot)
    return (this.#cellsOf(list) ?? this.#workedOut(list, spot))?.map(({ value, format }) =>
      typeof value === 'object' && value !== null ? value.error : formats.show(value, format, undefined).text,
    )
  }
  says(rule: InputRule, spot: RuleSpot): string {
    const shown = (stored: StoredFormula | undefined): string => {
      if (stored === undefined) return ''
      const text = writeFormula(this.#formulaAt(rule, stored, spot), {
          book: this.#book,
          sheet: this.#sheet,
          ...spot,
        }).replace(/^=/, ''),
        number = Number(text)
      return Number.isFinite(number) && (rule.kind === 'date' || rule.kind === 'time')
        ? new NumberFormats({ date1904: this.#book.calculation.date1904 }).show(
            number,
            rule.kind === 'date' ? 'd mmm yyyy' : 'h:mm',
            undefined,
          ).text
        : text
    }
    if (rule.checkbox !== undefined)
      return `${checkboxText(rule.checkbox.checked)} or ${checkboxText(rule.checkbox.unchecked)}`
    if (rule.kind === 'list' || rule.kind === 'none') return ruleKindWords[rule.kind]
    if (rule.kind === 'custom') return `a value for which ${shown(rule.first)} is true`
    return `${ruleKindWords[rule.kind]} ${comparisonWords[rule.compare]} ${shown(rule.first)}${rule.compare === 'between' || rule.compare === 'notBetween' ? ` and ${shown(rule.second)}` : ''}`
  }
  judge(rule: InputRule, spot: RuleSpot, value: Scalar): Verdict {
    if (rule.kind === 'none' || (value === null && rule.blankAllowed)) return 'fits'
    if (rule.first === undefined) return 'fits'
    const formulas = this.#formulas(rule, spot)
    if (rule.blankAllowed && formulas.some((formula) => this.#readsBlank(formula, spot))) return 'fits'
    if (rule.checkbox !== undefined)
      return ['checked', 'unchecked'].includes(checkboxState(rule.checkbox, value)) ? 'fits' : 'breaks'
    if (rule.kind === 'custom') return truthOf(this.#ask(formulas[0], spot))
    if (rule.kind === 'list') return value === null ? 'breaks' : this.#isChoice(rule, formulas[0], spot, value)
    const measured =
      rule.kind === 'textLength' ? shownScalar(value).length : typeof value === 'number' ? value : undefined
    if (measured === undefined || (rule.kind === 'whole' && !Number.isInteger(measured))) return 'breaks'
    const [from, to] = this.limits(rule, spot)
    if (typeof from !== 'number' || (formulas.length > 1 && typeof to !== 'number')) return 'unknown'
    return fitsLimits(rule, measured, from, typeof to === 'number' ? to : undefined) ? 'fits' : 'breaks'
  }
  limits(rule: InputRule, spot: RuleSpot): readonly (Scalar | undefined)[] {
    return this.#formulas(rule, spot).map((formula) => {
      const limit = this.#ask(formula, spot)
      return limit === null ? 0 : limit
    })
  }
  written(rule: InputRule, spot: RuleSpot): readonly string[] {
    const { row, column } = spot
    return this.#formulas(rule, spot).map((formula) =>
      writeFormula(formula, { book: this.#book, sheet: this.#sheet, row, column }).replace(/^=/, ''),
    )
  }
  #formulas(rule: InputRule, spot: RuleSpot): readonly Formula[] {
    return [rule.first, rule.second].flatMap((stored) =>
      stored === undefined ? [] : [this.#formulaAt(rule, stored, spot)],
    )
  }
  resultOf(text: string, spot: RuleSpot): Scalar | undefined {
    const formula = readFormula(text, { book: this.#book, sheet: this.#sheet, ...spot })
    return isRefusal(formula) ? undefined : this.#ask(formula, spot)
  }
  #ask(formula: Formula | undefined, spot: RuleSpot): Scalar | undefined {
    return formula === undefined ? undefined : this.#answers.ask(formula, { sheet: this.#sheet.id, ...spot })
  }
  #formulaAt(rule: InputRule, stored: StoredFormula, { row, column }: RuleSpot): Formula {
    const [area] = rule.areas,
      corner = area === undefined ? undefined : boxIn(this.#sheet, area),
      formula = loadFormula(stored)
    return corner === undefined || isPlain(stored)
      ? formula
      : moveFormula(
          formula,
          { rows: row - corner.fromRow, columns: column - corner.fromColumn },
          { book: this.#book, from: this.#sheet, to: this.#sheet },
        )
  }
  #readsBlank(formula: Formula, own: RuleSpot): boolean {
    return referencesIn(formula).some((reference) => {
      const on = reference.sheet === undefined ? this.#sheet : this.#book.sheet(reference.sheet),
        box = on === undefined ? undefined : boxOfReference(on, reference)
      if (
        on === undefined ||
        box === undefined ||
        box.fromRow !== box.toRow ||
        box.fromColumn !== box.toColumn ||
        (on === this.#sheet && contains(box, boxOf(own)))
      )
        return false
      return this.#value(on, reference.area.fromRow, reference.area.fromColumn) === null
    })
  }
  #isChoice(rule: InputRule, list: Formula | undefined, spot: RuleSpot, value: Exclude<Scalar, null>): Verdict {
    const text = shownScalar(value),
      choices = this.choices(rule, spot)
    if (
      choices?.some(
        (choice) =>
          choice === text ||
          (typeof value === 'number' && numberIn(choice, { date1904: this.#book.calculation.date1904 }) === value),
      ) === true
    )
      return 'fits'
    if (list === undefined || (rule.first !== undefined && plainText(rule.first) !== undefined)) return 'breaks'
    const within = this.#ask(
      membership(
        list,
        typeof value === 'string' ? quoted(value) : text,
        typeof value === 'string' ? quoted(value.replace(/[~*?]/g, '~$&')) : text,
      ),
      spot,
    )
    return typeof within === 'boolean' ? (within ? 'fits' : 'breaks') : 'unknown'
  }
  #cellsOf(formula: Formula): readonly { readonly value: Scalar; readonly format: string }[] | undefined {
    const [part, ...more] = formula.parts.filter((p) => typeof p !== 'string' || p.trim() !== '')
    if (typeof part === 'string' && more.length === 0) {
      const named = this.#book.names.find(
        (n) =>
          n.name.toLowerCase() === part.trim().toLowerCase() && (n.sheet === undefined || n.sheet === this.#sheet.id),
      )
      return named === undefined ? undefined : this.#cellsOf(loadFormula(named.means))
    }
    if (part === undefined || typeof part === 'string' || more.length > 0) return undefined
    const on = part.sheet === undefined ? this.#sheet : this.#book.sheet(part.sheet),
      box = on === undefined ? undefined : boxOfReference(on, part),
      found: { readonly value: Scalar; readonly format: string }[] = []
    if (on === undefined || box === undefined) return undefined
    for (
      let row = box.fromRow;
      row <= Math.min(box.toRow, Math.max(box.fromRow, on.used.rows)) && found.length < mostChoices;
      row++
    )
      for (let column = box.fromColumn; column <= box.toColumn && found.length < mostChoices; column++) {
        const r = on.rows.keyAt(row),
          c = on.columns.keyAt(column),
          cell = r === undefined || c === undefined ? undefined : on.cell(r, c),
          value = r === undefined || c === undefined ? null : this.#value(on, r, c)
        if (value !== null && value !== '')
          found.push({ value, format: this.#book.style(cell?.style ?? 0).numberFormat })
      }
    return found
  }
  #workedOut(
    list: Formula,
    spot: RuleSpot,
  ): readonly { readonly value: Scalar; readonly format: string }[] | undefined {
    const size = this.#ask(combined(list, ['ROWS(', list, ')*COLUMNS(', list, ')']), spot),
      found: { readonly value: Scalar; readonly format: string }[] = []
    if (typeof size !== 'number') return undefined
    for (let n = 1; n <= Math.min(size, mostChoices); n++) {
      const value = this.#ask(combined(list, ['T(""&INDEX(', list, `,${n}))`]), spot)
      if (value !== undefined && value !== null && value !== '') found.push({ value, format: 'General' })
    }
    return found
  }
}
export function judgeTyped(
  book: WorkbookReader,
  sheet: SheetReader,
  spot: RuleSpot,
  offered: Offered,
): Judged | undefined {
  const rule = ruleAt(sheet, spot)
  if (rule === undefined || rule.silent === true || rule.kind === 'none') return undefined
  calculatorOf(book)?.readAhead()
  const value = 'value' in offered ? offered.value : new InputRules(book, sheet).resultOf(offered.formula, spot),
    verdict = value === undefined ? 'unknown' : verdictOn(book, sheet, rule, spot, value)
  if (verdict === 'fits') return undefined
  if (verdict === 'unknown')
    return {
      kind: 'information',
      message: 'This cell has a rule for what may be typed. It could not be worked out here, so nothing was checked',
    }
  return {
    kind: rule.strict,
    message: rule.errorText ?? `This cell takes ${new InputRules(book, sheet).says(rule, spot)}`,
  }
}
function verdictOn(book: WorkbookReader, sheet: SheetReader, rule: InputRule, spot: RuleSpot, value: Scalar): Verdict {
  const calc = calculatorOf(book)
  const judge = (): Verdict => new InputRules(book, sheet, calc?.workings.cells).judge(rule, spot, value)
  if ([rule.first, rule.second].every((stored) => stored === undefined || isPlain(stored))) return judge()
  const row = sheet.rows.keyAt(spot.row),
    column = sheet.columns.keyAt(spot.column)
  return row === undefined || column === undefined
    ? 'unknown'
    : (calc?.suppose([{ sheet: sheet.id, row, column, value }], judge) ?? 'unknown')
}

export interface Written {
  readonly sheet: SheetReader
  readonly box: Box
}
export interface RulesBroken {
  readonly count: number
  readonly message: string
}
const mostJudged = 20_000,
  mostSaid = 3
export function rulesBroken(book: WorkbookReader, written: readonly Written[]): RulesBroken | undefined {
  const seen = new Set<string>(),
    broken: { readonly at: string; readonly takes: string }[] = []
  let judged = 0,
    unknown = 0,
    left = false
  for (const sheet of new Set(written.map((w) => w.sheet))) {
    const rules = sheet.parts.inputRules.filter((rule) => rule.silent !== true && rule.kind !== 'none')
    if (rules.length > 0) calculatorOf(book)?.readAhead()
    const judge = new InputRules(book, sheet)
    for (const rule of rules)
      for (const area of rule.areas)
        for (const { box } of written.filter((w) => w.sheet === sheet)) {
          const its = boxIn(sheet, area),
            both = its === undefined ? undefined : meet(its, box)
          if (both === undefined) continue
          for (let row = both.fromRow; row <= Math.min(both.toRow, sheet.used.rows); row++)
            for (let column = both.fromColumn; column <= Math.min(both.toColumn, sheet.used.columns); column++) {
              const r = sheet.rows.keyAt(row),
                c = sheet.columns.keyAt(column),
                value = r === undefined || c === undefined ? null : shownValue(sheet.cell(r, c)),
                at = `${quotedSheet(sheet.name)}!${writeBox(boxOf({ row, column }))}`
              if (value === null || seen.has(at)) continue
              if (judged === mostJudged) {
                left = true
                break
              }
              seen.add(at)
              judged++
              const verdict = judge.judge(rule, { row, column }, value)
              if (verdict === 'unknown') unknown++
              if (verdict === 'breaks')
                broken.push({ at, takes: broken.length < mostSaid ? judge.says(rule, { row, column }) : '' })
            }
        }
  }
  if (broken.length === 0 && unknown === 0) return undefined
  const says = [
    ...(broken.length === 0
      ? []
      : [
          `${broken.length === 1 ? 'A new value breaks the rule of its cell' : `${broken.length} new values break the rules of their cells`}${broken.length > mostSaid ? `: ${namesInShort(broken.map((b) => b.at))}` : ''}. ${broken
            .slice(0, mostSaid)
            .map((b) => `${b.at} takes ${b.takes}`)
            .join('. ')}`,
        ]),
    ...(unknown === 0 ? [] : [`${unknown} of the rules could not be worked out here, so those cells were not checked`]),
    ...(left ? [`Only the first ${mostJudged} cells were checked`] : []),
  ]
  return { count: broken.length, message: says.join('. ') }
}
