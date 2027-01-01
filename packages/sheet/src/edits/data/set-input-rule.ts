import { taking, defineEdit, isRefusal, listOf, placeFrom, record, refuse, ownData } from '@office/core'
import { Schema } from 'effect'
import { loadFormula } from '../../calculator/formula-text.ts'
import { hereOf, within } from '../../changing/edit-parts.ts'
import { inputRuleWith } from '../../changing/follow-parts.ts'
import { Allowed, Help, rulePartsFrom, WhenWrong, whyNotChoices } from '../../changing/input-rule-input.ts'
import { RangeAddress, SheetName } from '../../changing/inputs.ts'
import { seedFrom } from '../../changing/new-keys.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { whyNotWorkedOut } from '../../changing/rule-input.ts'
import { rulesWithout } from '../../changing/rules-without.ts'
import { Touches } from '../../changing/touching.ts'
import { locate, locateSheet } from '../../changing/where.ts'
import { whyGuarded } from '../../changing/writing.ts'
import { boxIn } from '../../model/boxes.ts'
import { Area } from '../../model/cell.ts'
import { RuleId, SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { InputRule } from '../../model/sheet-parts.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'
const readInputRule = ownData(InputRule)

const styles = { stop: 'stop', warn: 'warning', mention: 'information', nothing: 'stop' } as const
export const setInputRule = defineEdit<WorkbookReader, Workbook>()({
  name: 'setInputRule',
  version: 1,
  role: 'editor',
  says: 'Say what may be typed into cells: one of a list, numbers, dates or times within limits, or what a formula allows. It takes the place of the rule in that range, or of the one rule you name. Read objects Sheet1!@rules for the numbered rules or Sheet1!@rules:B2 for the bounds and choices of one cell',
  input: taking({
    range: Schema.optional(RangeAddress).annotate({
      description: 'The cells. Left out only with "only", and then the rule keeps its cells',
    }),
    rule: Schema.NullOr(Allowed).annotate({ description: 'null takes the rule away' }),
    blankAllowed: Schema.optional(Schema.Boolean).annotate({ description: 'Left out, an empty cell is fine' }),
    help: Schema.optional(Help),
    whenWrong: Schema.optional(WhenWrong),
    only: Schema.optional(
      taking({
        sheet: SheetName,
        rule: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1)).annotate({
          description: 'Its number on the sheet, 1 for the first',
        }),
      }),
    ).annotate({ description: 'Change only this rule' }),
  }),
  stored: record({
    sheet: SheetId,
    area: Area,
    rule: Schema.NullOr(InputRule),
    only: Schema.optional(record({ id: RuleId, areas: listOf(Area) })),
  }),
  refuses: ['deleted', 'not_allowed', 'unsupported', 'not_a_line'],
  resolve: (book, { range, rule, blankAllowed = true, help, whenWrong, only }, { ids }) => {
    const on = only === undefined ? undefined : locateSheet(book, only.sheet),
      one = on === undefined || isRefusal(on) ? undefined : on.parts.inputRules[(only?.rule ?? 0) - 1],
      [kept] = one?.areas ?? []
    if (isRefusal(on)) return on
    if (on !== undefined && (one === undefined || kept === undefined))
      return refuse(
        'invalid',
        `${on.name} has ${on.parts.inputRules.length} rules for typing, so there is no rule ${only?.rule ?? 0}`,
      )
    const asked = range === undefined ? undefined : locate(book, range),
      was = on === undefined || kept === undefined ? undefined : boxIn(on, kept),
      at =
        asked ??
        (on === undefined || kept === undefined || was === undefined
          ? undefined
          : { sheet: on, area: kept, box: was, whole: 'cells' as const })
    if (isRefusal(at)) return at
    if (at === undefined) return refuse('invalid', 'Give "range", or "only" with the number of one rule')
    if (on !== undefined && on.id !== at.sheet.id)
      return refuse('invalid', 'A rule stays on its sheet. Make a new one on the other sheet')
    if (only !== undefined && rule === null && range !== undefined)
      return refuse('invalid', 'To remove a numbered rule, leave out the replacement range')
    const same = one === undefined ? {} : { only: { id: one.id, areas: range === undefined ? one.areas : [at.area] } }
    if (rule === null) return { sheet: at.sheet.id, area: at.area, rule: null, ...same }
    const parts = rulePartsFrom(book, at, rule),
      { do: act = 'stop', title, text } = whenWrong ?? {}
    if (isRefusal(parts)) return parts
    const next = readInputRule({
      ...parts,
      id: one?.id ?? `e_${seedFrom(ids)}i`,
      areas: same.only?.areas ?? [at.area],
      blankAllowed,
      strict: styles[act],
      ...(act === 'nothing' ? { silent: true } : {}),
      ...(title === undefined ? {} : { errorTitle: title }),
      ...(text === undefined ? {} : { errorText: text }),
      ...(help?.title === undefined ? {} : { promptTitle: help.title }),
      ...(help === undefined ? {} : { promptText: help.text }),
    })
    return { sheet: at.sheet.id, area: at.area, rule: next, ...same }
  },
  check: (book, { sheet, area, rule, only }) =>
    within(
      hereOf(book, sheet, area),
      'That range',
      (here) =>
        (only === undefined || here.sheet.parts.inputRules.some((r) => r.id === only.id)
          ? undefined
          : missing('That rule')) ??
        saysNo(whyGuarded(here.sheet, 'changing input rules')) ??
        whyNotWorkedOut(book, sheet, [rule?.first, rule?.second]) ??
        (rule?.kind === 'list' && rule.first !== undefined ? whyNotChoices(book, sheet, rule.first) : undefined),
    ),
  touches: (book, { sheet, area, rule, only }) => {
    const here = hereOf(book, sheet, area),
      touches = new Touches(book)
    if (here !== undefined) {
      const boxes =
        only === undefined
          ? [here.box]
          : [...only.areas, ...(here.sheet.parts.inputRules.find((r) => r.id === only.id)?.areas ?? [])].flatMap(
              (a) => boxIn(here.sheet, a) ?? [],
            )
      touches.boxes(here.sheet, boxes, 'writes', 'format')
      touches.linksAndRules(here.sheet, boxes)
    }
    touches.formulas(
      sheet,
      [rule?.first, rule?.second].flatMap((f) => (f === undefined ? [] : [loadFormula(f)])),
    )
    return touches.done({ uses: placeFrom(sheet), what: 'existence' })
  },
  apply: (book, { sheet, area, rule, only }) =>
    undoable(book, (to) => {
      const here = hereOf(book, sheet, area),
        { inputRules } = to.sheet(sheet).parts
      if (here === undefined) return
      if (only !== undefined) {
        const others = inputRules.filter((r) => r.id !== only.id),
          free = only.areas
            .flatMap((a) => boxIn(here.sheet, a) ?? [])
            .reduce<readonly InputRule[]>((list, box) => rulesWithout(to, sheet, list, box, inputRuleWith), others),
          at = inputRules.findIndex((r) => r.id === only.id)
        to.part(sheet, 'inputRules', [...free.slice(0, at), ...(rule === null ? [] : [rule]), ...free.slice(at)])
        return
      }
      to.part(sheet, 'inputRules', [
        ...rulesWithout(to, sheet, inputRules, here.box, inputRuleWith),
        ...(rule === null ? [] : [rule]),
      ])
    }),
  example: {
    range: 'Revenue!F3:F6',
    rule: { allow: 'list', from: ['Actual', 'Forecast'] },
    whenWrong: { do: 'stop', text: 'Choose Actual or Forecast' },
  },
})
