import { defineEdit, isRefusal, listOf, placeFrom, record } from '@office/core'
import { z } from 'zod'
import { loadFormula } from '../../calculator/formula-text.ts'
import { hereOf, within } from '../../changing/edit-parts.ts'
import { formatRuleWith } from '../../changing/follow-parts.ts'
import { RuleInput, ruleFrom } from '../../changing/format-rule-input.ts'
import { RangeAddress } from '../../changing/inputs.ts'
import { seedFrom } from '../../changing/new-keys.ts'
import { saysNo } from '../../changing/refusing.ts'
import { whyNotWorkedOut } from '../../changing/rule-input.ts'
import { rulesWithout } from '../../changing/rules-without.ts'
import { Touches } from '../../changing/touching.ts'
import { locate } from '../../changing/where.ts'
import { whyProtected } from '../../changing/writing.ts'
import { Area } from '../../model/cell.ts'
import { RuleId, SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { FormatRule } from '../../model/sheet-parts.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const setConditionalFormats = defineEdit<WorkbookReader, Workbook>()({
  name: 'setConditionalFormats', version: 1, role: 'editor', says: 'Colour cells, or mark them with bars or icons, depending on what they hold. These rules take the place of the ones in that range',
  input: z.strictObject({
    range: RangeAddress, rules: z.array(RuleInput).max(100).nullable().describe('In order, the most important first. null takes all rules away'),
    keepOthers: z.boolean().optional().describe('Say true to put these above the rules that are there already, and to keep those'),
  }),
  stored: record({ sheet: SheetId, area: Area, rules: listOf(FormatRule), keepOthers: z.boolean() }),
  refuses: ['deleted', 'not_allowed', 'unsupported'],
  resolve: (book, { range, rules, keepOthers = false }, { ids }) => {
    const at = locate(book, range), seed = seedFrom(ids)
    if (isRefusal(at)) return at
    const first = Math.min(1, ...at.sheet.parts.formatRules.map((r) => r.priority)) - (rules?.length ?? 0), made: FormatRule[] = []
    for (const [i, rule] of (rules ?? []).entries()) {
      const next = ruleFrom({ book, at, id: RuleId.parse(`e_${seed}f${i}`), priority: first + i }, rule)
      if (isRefusal(next)) return next
      made.push(next)
    }
    return { sheet: at.sheet.id, area: at.area, rules: made, keepOthers }
  },
  check: (book, { sheet, area, rules }) => within(hereOf(book, sheet, area), 'That range', (here) => saysNo(whyProtected(here.sheet, 'formatCells', 'changing formats')) ?? whyNotWorkedOut(book, rules.flatMap((r) => [...r.formulas, ...r.stops.map((s) => s.value)]))),
  touches: (book, { sheet, area, rules }) => {
    const here = hereOf(book, sheet, area), touches = new Touches(book)
    if (here !== undefined) touches.boxes(here.sheet, [here.box], 'writes', 'format')
    touches.formulas(sheet, rules.flatMap((r) => [...r.formulas, ...r.stops.flatMap((s) => s.value ?? [])]).map(loadFormula))
    return touches.done({ uses: placeFrom(sheet), what: 'existence' })
  },
  apply: (book, { sheet, area, rules, keepOthers }) => undoable(book, (to) => {
    const here = hereOf(book, sheet, area), { formatRules } = to.sheet(sheet).parts
    if (here !== undefined) to.part(sheet, 'formatRules', [...rules, ...(keepOthers ? formatRules : rulesWithout(to, sheet, formatRules, here.box, formatRuleWith))])
  }),
  example: { range: 'Revenue!D3:D7', rules: [{ when: 'value', is: 'lessThan', value: 0.12, look: { fill: '#FFC7CE', colour: '#9C0006' } }] },
})
