import { placeFrom, refuse, type Refusal, type Role } from '@office/core'
import { calculatorOf } from '../calculator/calculate.ts'
import { InputRules, ruleAt, type RuleSpot } from '../calculator/input-rules.ts'
import { actsWhenWrong, allows } from '../model/input-rule-words.ts'
import { readSpot, splitSheet } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import { shownValue } from '../model/cell.ts'
import { placeOfCell } from '../model/place.ts'
import type { InputRule } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { markOf } from './marks.ts'
import type { ObjectPage } from './objects.ts'
import { boxName, cellName, notThere } from './places.ts'

interface RulesAsk {
  readonly place: string
  readonly limit: number
  readonly after: string | undefined
  readonly previews: boolean
  readonly role: Role | undefined
}
const mostChoicesShown = 100
const measured: ReadonlySet<InputRule['kind']> = new Set(['whole', 'decimal', 'date', 'time', 'textLength'])
const mayInspect = (role: Role | undefined): boolean => role === undefined || role === 'editor' || role === 'owner'

function definition(sheet: SheetReader, rule: InputRule, formulas: readonly string[]) {
  const { kind, compare, dropdown, checkbox, blankAllowed, strict, silent, errorTitle, errorText } = rule
  return {
    number: sheet.parts.inputRules.indexOf(rule) + 1,
    areas: rule.areas.flatMap((area) => {
      const box = boxIn(sheet, area)
      return box === undefined ? [] : [boxName({ sheet, whole: 'cells', box })]
    }),
    allow: checkbox === undefined ? allows[kind] : 'checkbox',
    is: measured.has(kind) ? compare : undefined,
    formulas: checkbox === undefined ? formulas : undefined,
    dropdown: kind === 'list' ? dropdown : undefined,
    checkbox,
    blankAllowed,
    help:
      rule.promptTitle === undefined && rule.promptText === undefined
        ? undefined
        : { title: rule.promptTitle, text: rule.promptText, shown: rule.promptHidden !== true },
    whenWrong: { do: silent === true ? 'nothing' : actsWhenWrong[strict], title: errorTitle, text: errorText },
  }
}
function listed(book: WorkbookReader, sheet: SheetReader, rule: InputRule): ObjectPage['objects'] {
  const [first] = rule.areas,
    corner = first === undefined ? undefined : boxIn(sheet, first)
  if (corner === undefined) return []
  const formulas = new InputRules(book, sheet).written(rule, { row: corner.fromRow, column: corner.fromColumn }),
    its = definition(sheet, rule, formulas)
  return [{ kind: 'inputRule', id: placeFrom(rule.id), place: its.areas[0] ?? sheet.name, text: JSON.stringify(its) }]
}
function inForce(book: WorkbookReader, sheet: SheetReader, spot: RuleSpot): ObjectPage | Refusal {
  const row = sheet.rows.keyAt(spot.row),
    column = sheet.columns.keyAt(spot.column)
  if (row === undefined || column === undefined) return refuse('deleted', 'The cell is outside the sheet')
  const rule = ruleAt(sheet, spot)
  if (rule === undefined) return { objects: [], marks: new Map() }
  calculatorOf(book)?.readAhead()
  const rules = new InputRules(book, sheet),
    value = shownValue(sheet.cell(row, column)),
    verdict = rules.judge(rule, spot, value),
    choices = rule.checkbox === undefined ? rules.choices(rule, spot) : undefined,
    id = placeOfCell(sheet.id, row, column),
    mark = markOf(book, id)
  const text = JSON.stringify({
    ...definition(sheet, rule, rules.written(rule, spot)),
    bounds: measured.has(rule.kind) ? rules.limits(rule, spot).map((limit) => limit ?? null) : undefined,
    choices: choices?.slice(0, mostChoicesShown),
    choicesComplete: choices === undefined ? undefined : choices.length <= mostChoicesShown,
    takes: rules.says(rule, spot),
    state: value === null ? 'blank' : verdict,
  })
  return {
    objects: [{ kind: 'inputRule', id, place: cellName(sheet, spot.row, spot.column), text }],
    marks: mark === undefined ? new Map() : new Map([[id, mark]]),
  }
}

export function inputRuleObjects(book: WorkbookReader, ask: RulesAsk): ObjectPage | Refusal | undefined {
  const { place, limit, after, previews, role } = ask,
    { sheet: name, rest } = splitSheet(place)
  if (name === undefined || (rest !== '@rules' && !rest.startsWith('@rules:'))) return undefined
  if (!mayInspect(role)) return refuse('not_allowed', 'Only an editor can inspect the rules for typing')
  if (previews) return refuse('invalid', 'Inspect input rules separately from other previews')
  const sheet = book.sheetNamed(name)
  if (sheet === undefined) return notThere(book, place)
  if (!Number.isSafeInteger(limit) || limit < 1 || limit > 500)
    return refuse('invalid', 'Choose between 1 and 500 rules')
  if (rest !== '@rules') {
    const spot = readSpot(rest.slice('@rules:'.length)),
      box = spot?.box
    if (
      spot?.sheet !== undefined ||
      spot?.whole !== 'cells' ||
      box === undefined ||
      box.fromColumn !== box.toColumn ||
      box.fromRow !== box.toRow ||
      after !== undefined
    )
      return refuse('invalid', 'Inspect one cell such as Sheet1!@rules:B2')
    return inForce(book, sheet, { row: box.fromRow, column: box.fromColumn })
  }
  const rules = sheet.parts.inputRules,
    offset = Number(after ?? 0)
  if (!Number.isSafeInteger(offset) || offset < 0 || offset >= Math.max(1, rules.length))
    return refuse('invalid', 'Use the next page of input rules')
  return {
    objects: rules.slice(offset, offset + limit).flatMap((rule) => listed(book, sheet, rule)),
    marks: new Map(),
    ...(offset + limit < rules.length ? { next: String(offset + limit) } : {}),
  }
}
