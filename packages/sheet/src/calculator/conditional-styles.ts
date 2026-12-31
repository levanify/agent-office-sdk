import { Schema } from 'effect'
import { loadFormula, moveFormula } from './formula-text.ts'
import type { Box } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import { shownValue, type Cell, type Formula, type Scalar, type StoredFormula } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import type { FormatRule } from '../model/sheet-parts.ts'
import { FixedColour, type Borders, type CellStyle, type Fill, type Colour } from '../model/style.ts'
import type { SheetMoment, SheetReader, WorkbookReader } from '../model/workbook.ts'
import { serialOf } from '../values/typed-number.ts'
import { insideOf } from './table-looks.ts'
import { mixed } from './mixing.ts'
import { plainAnswer } from './plain-answer.ts'
import { holds } from './rule-tests.ts'
import { RuleValues, type Limit } from './rule-values.ts'

const joinedBorders = (own: Borders, rule: Borders | undefined): Borders =>
  rule === undefined
    ? own
    : { ...own, ...Object.fromEntries(Object.entries(rule).filter(([, line]) => line !== undefined)) }
interface Palette {
  readonly colour: (value: Colour | undefined) => string | undefined
}
type Indicator<Result> = (value: number, limits: readonly number[], rule: FormatRule) => Result | undefined
interface Effects<Bar, Icon> extends Palette {
  readonly bar?: Indicator<Bar>
  readonly icon?: Indicator<Icon>
}
export interface RuleLook<Bar, Icon> {
  readonly style: CellStyle
  readonly bar: Bar | undefined
  readonly icon: Icon | undefined
  readonly valueHidden: boolean
}
export type Asker = (
  formula: Formula,
  at: { readonly sheet: SheetId; readonly row: number; readonly column: number },
) => Scalar | undefined
interface Ready {
  readonly rule: FormatRule
  readonly boxes: readonly Box[]
  readonly formulas: readonly Formula[]
  readonly stops: readonly (StoredFormula | undefined)[]
}
const wide = 20_000

export class ConditionalStyles<Bar = never, Icon = never> {
  readonly #book: WorkbookReader
  readonly #sheet: SheetReader
  readonly #looks: Effects<Bar, Icon>
  readonly #ask: Asker
  #ready: readonly Ready[]
  readonly #values = new Map<FormatRule, RuleValues>()
  readonly #limits = new Map<FormatRule, readonly number[] | undefined>()
  readonly #known = new Map<number, RuleLook<Bar, Icon> | undefined>()
  readonly #styles = new Map<CellStyle, Map<string, CellStyle>>()
  readonly #doubts = new Set<string>()
  #seen: SheetMoment | undefined
  constructor(book: WorkbookReader, sheet: SheetReader, looks: Effects<Bar, Icon>, ask: Asker) {
    this.#book = book
    this.#sheet = sheet
    this.#looks = looks
    this.#ask = ask
    this.#ready = this.#prepare()
    this.#seen = sheet.columnsTouched?.(undefined).now
  }
  get doubts(): readonly string[] {
    return [...this.#doubts]
  }
  readonly changed = (): void => {
    this.#limits.clear()
    this.#known.clear()
    this.#doubts.clear()
    this.#ready = this.#prepare()
    this.#forgetValues()
  }
  readonly at = (
    row: number,
    column: number,
    cell: Cell | undefined,
    style: CellStyle,
  ): RuleLook<Bar, Icon> | undefined => {
    if (this.#ready.length === 0) return undefined
    const key = row * wide + column
    if (this.#known.has(key)) return this.#known.get(key)
    const look = this.#work(row, column, cell, style)
    this.#known.set(key, look)
    return look
  }
  #forgetValues(): void {
    const touched = this.#sheet.columnsTouched?.(this.#seen),
      places = touched?.columns?.map((column) => this.#sheet.columns.positionOf(column) ?? 0),
      boxes = new Map(this.#ready.map((r) => [r.rule, r.boxes]))
    this.#seen = touched?.now
    for (const rule of this.#values.keys())
      if (
        places === undefined ||
        boxes.get(rule)?.every((box) => places.every((at) => at < box.fromColumn || at > box.toColumn)) !== true
      )
        this.#values.delete(rule)
  }
  #prepare(): readonly Ready[] {
    return this.#sheet.parts.formatRules
      .map((rule): Ready => ({
        rule,
        boxes: rule.areas.flatMap((area) => boxIn(this.#sheet, area) ?? []),
        formulas: rule.formulas.map(loadFormula),
        stops: rule.stops.map((s) => s.value),
      }))
      .filter((r) => r.boxes.length > 0)
      .sort((a, b) => a.rule.priority - b.rule.priority)
  }
  inspect(row: number, column: number, cell: Cell | undefined, style: CellStyle) {
    const matched: string[] = []
    const result = this.#work(row, column, cell, style, (id) => {
      matched.push(id)
    })
    return { matched, result }
  }
  #work(
    row: number,
    column: number,
    cell: Cell | undefined,
    style: CellStyle,
    matched?: (id: string) => void,
  ): RuleLook<Bar, Icon> | undefined {
    const value = shownValue(cell),
      dressed: FormatRule[] = []
    let bar: Bar | undefined,
      icon: Icon | undefined,
      scale: string | undefined,
      valueHidden = false
    for (const ready of this.#ready) {
      const { rule, boxes } = ready
      if (!boxes.some((box) => insideOf(box, row, column))) continue
      const met = holds(
        rule,
        value,
        () => this.#valuesOf(ready),
        (n) => this.#asked(ready, n, row, column),
        this.#today(),
      )
      if (met === undefined)
        this.#doubts.add('A conditional format was left out, because its formula could not be worked out')
      if (met !== true) continue
      if (
        typeof value === 'number' &&
        (rule.kind === 'colorScale' || rule.kind === 'dataBar' || rule.kind === 'iconSet')
      ) {
        const limits = this.#limitsOf(ready)
        if (limits === undefined) {
          this.#doubts.add('A conditional format was left out, because its formula could not be worked out')
          continue
        }
        if (rule.kind === 'colorScale') scale ??= scaled(value, limits, rule, this.#looks)
        else if (rule.kind === 'dataBar') {
          if (bar === undefined) {
            bar = this.#looks.bar?.(value, limits, rule)
            valueHidden ||= rule.valueShown === false
          }
        } else if (icon === undefined) {
          icon = this.#looks.icon?.(value, limits, rule)
          valueHidden ||= rule.valueShown === false
        }
      } else dressed.push(rule)
      matched?.(rule.id)
      if (rule.stop) break
    }
    if (dressed.length === 0 && bar === undefined && icon === undefined && scale === undefined) return undefined
    return { style: this.#dress(style, dressed, scale), bar, icon, valueHidden }
  }
  #valuesOf({ rule, boxes }: Ready): RuleValues {
    const known = this.#values.get(rule) ?? new RuleValues(this.#sheet, boxes)
    this.#values.set(rule, known)
    return known
  }
  #limitsOf(ready: Ready): readonly number[] | undefined {
    const { rule, stops } = ready
    if (this.#limits.has(rule)) return this.#limits.get(rule)
    const values = this.#valuesOf(ready),
      limits: number[] = []
    for (const [i, stop] of rule.stops.entries()) {
      const stored = stops[i],
        needs = stop.at !== 'min' && stop.at !== 'max',
        answer = stored === undefined || !needs ? undefined : this.#answer(loadFormula(stored), 1, 1)
      if (needs && typeof answer !== 'number') {
        this.#limits.set(rule, undefined)
        return undefined
      }
      const limit: Limit = {
        at: stop.at,
        value: typeof answer === 'number' ? answer : undefined,
        inclusive: stop.inclusive !== false,
      }
      limits.push(values.placeOf(limit))
    }
    this.#limits.set(rule, limits)
    return limits
  }
  #asked({ boxes, formulas }: Ready, n: number, row: number, column: number): Scalar | undefined {
    const formula = formulas[n],
      corner = boxes[0]
    if (formula === undefined || corner === undefined) return undefined
    const by = { rows: row - corner.fromRow, columns: column - corner.fromColumn }
    return this.#answer(
      by.rows === 0 && by.columns === 0
        ? formula
        : moveFormula(formula, by, { book: this.#book, from: this.#sheet, to: this.#sheet }),
      row,
      column,
    )
  }
  #answer(formula: Formula, row: number, column: number): Scalar | undefined {
    const plain = plainAnswer(formula, this.#book, this.#sheet)
    return plain === undefined ? this.#ask(formula, { sheet: this.#sheet.id, row, column }) : plain.value
  }
  #today(): { readonly serial: number | undefined; readonly date1904: boolean } {
    const { day, date1904 } = this.#book.calculation,
      found = day === undefined ? null : /^(\d{4})-(\d\d)-(\d\d)/.exec(day)
    return {
      serial:
        found === null
          ? undefined
          : serialOf(Number(found[1]), Number(found[2]), Number(found[3])) - (date1904 ? 1462 : 0),
      date1904,
    }
  }
  #dress(style: CellStyle, rules: readonly FormatRule[], scale: string | undefined): CellStyle {
    if (rules.length === 0 && scale === undefined) return style
    const key = `${rules.map((r) => r.id).join()}|${scale ?? ''}`,
      made = this.#styles.get(style) ?? new Map<string, CellStyle>(),
      known = made.get(key)
    if (known !== undefined) return known
    let { font, fill, borders, numberFormat } = style,
      ownFill: Fill | undefined =
        scale === undefined
          ? undefined
          : { pattern: 'solid', colour: { rgb: Schema.decodeUnknownSync(FixedColour)(scale.toUpperCase()) } },
      edges: Borders | undefined
    for (const { style: next } of [...rules].reverse()) {
      if (next === undefined) continue
      const {
        bold = font.bold,
        italic = font.italic,
        strike = font.strike,
        underline = font.underline,
      } = next.font ?? {}
      font = {
        ...font,
        bold,
        italic,
        strike,
        underline,
        ...(next.fontColour === undefined ? {} : { colour: next.fontColour }),
      }
      if (next.fill !== undefined && next.fill.pattern !== 'none') ownFill = next.fill
      edges = edges === undefined ? next.borders : joinedBorders(edges, next.borders)
      numberFormat = next.numberFormat ?? numberFormat
    }
    fill = ownFill ?? fill
    borders = joinedBorders(borders, edges)
    const dressed: CellStyle = { ...style, font, fill, borders, numberFormat }
    made.set(key, dressed)
    this.#styles.set(style, made)
    return dressed
  }
}
function scaled(value: number, limits: readonly number[], rule: FormatRule, looks: Palette): string | undefined {
  const colours = rule.stops.map((s) => looks.colour(s.colour) ?? '#FFFFFF'),
    above = limits.findIndex((limit) => value < limit)
  if (above === 0) return colours[0]
  if (above < 0) return colours.at(-1)
  const low = limits[above - 1] ?? 0,
    high = limits[above] ?? low
  return mixed(
    colours[above - 1] ?? '#FFFFFF',
    colours[above] ?? '#FFFFFF',
    high === low ? 1 : (value - low) / (high - low),
  )
}
