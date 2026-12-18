import { defineEdit, isRefusal, placeFrom, record } from '@office/core'
import { z } from 'zod'
import { loadFormula } from '../../calculator/formula-text.ts'
import { hereOf, within } from '../../changing/edit-parts.ts'
import { inputRuleWith } from '../../changing/follow-parts.ts'
import { Allowed, Help, rulePartsFrom, WhenWrong, whyNotChoices } from '../../changing/input-rule-input.ts'
import { RangeAddress } from '../../changing/inputs.ts'
import { seedFrom } from '../../changing/new-keys.ts'
import { saysNo } from '../../changing/refusing.ts'
import { whyNotWorkedOut } from '../../changing/rule-input.ts'
import { rulesWithout } from '../../changing/rules-without.ts'
import { Touches } from '../../changing/touching.ts'
import { locate } from '../../changing/where.ts'
import { whyGuarded } from '../../changing/writing.ts'
import { Area } from '../../model/cell.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { InputRule } from '../../model/sheet-parts.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const styles = { stop: 'stop', warn: 'warning', mention: 'information', nothing: 'stop' } as const
export const setInputRule = defineEdit<WorkbookReader, Workbook>()({
  name: 'setInputRule', version: 1, role: 'editor', says: 'Say what may be typed into cells: one of a list, numbers, dates or times within limits, or what a formula allows. It takes the place of the rule in that range',
  input: z.strictObject({
    range: RangeAddress, rule: Allowed.nullable().describe('null takes the rule away'), blankAllowed: z.boolean().optional().describe('Left out, an empty cell is fine'), help: Help.optional(), whenWrong: WhenWrong.optional(),
  }),
  stored: record({ sheet: SheetId, area: Area, rule: InputRule.nullable() }),
  refuses: ['deleted', 'not_allowed', 'unsupported', 'not_a_line'],
  resolve: (book, { range, rule, blankAllowed = true, help, whenWrong }, { ids }) => {
    const at = locate(book, range)
    if (isRefusal(at)) return at
    if (rule === null) return { sheet: at.sheet.id, area: at.area, rule: null }
    const parts = rulePartsFrom(book, at, rule), { do: act = 'stop', title, text } = whenWrong ?? {}
    if (isRefusal(parts)) return parts
    const next = InputRule.parse({
      ...parts, id: `e_${seedFrom(ids)}i`, areas: [at.area], blankAllowed, strict: styles[act], ...(act === 'nothing' ? { silent: true } : {}),
      ...(title === undefined ? {} : { errorTitle: title }), ...(text === undefined ? {} : { errorText: text }), ...(help?.title === undefined ? {} : { promptTitle: help.title }), ...(help === undefined ? {} : { promptText: help.text }),
    })
    return { sheet: at.sheet.id, area: at.area, rule: next }
  },
  check: (book, { sheet, area, rule }) => within(hereOf(book, sheet, area), 'That range', (here) => saysNo(whyGuarded(here.sheet, 'changing input rules')) ?? whyNotWorkedOut(book, [rule?.first, rule?.second]) ?? (rule?.kind === 'list' && rule.first !== undefined ? whyNotChoices(book, sheet, rule.first) : undefined)),
  touches: (book, { sheet, area, rule }) => {
    const here = hereOf(book, sheet, area), touches = new Touches(book)
    if (here !== undefined) touches.boxes(here.sheet, [here.box], 'writes', 'format')
    touches.formulas(sheet, [rule?.first, rule?.second].flatMap((f) => (f === undefined ? [] : [loadFormula(f)])))
    return touches.done({ uses: placeFrom(sheet), what: 'existence' })
  },
  apply: (book, { sheet, area, rule }) => undoable(book, (to) => {
    const here = hereOf(book, sheet, area), { inputRules } = to.sheet(sheet).parts
    if (here !== undefined) to.part(sheet, 'inputRules', [...rulesWithout(to, sheet, inputRules, here.box, inputRuleWith), ...(rule === null ? [] : [rule])])
  }),
  example: { range: 'Revenue!F3:F6', rule: { allow: 'list', from: ['Actual', 'Forecast'] }, whenWrong: { do: 'stop', text: 'Choose Actual or Forecast' } },
})
