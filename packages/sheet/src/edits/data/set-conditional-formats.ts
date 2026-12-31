import { taking, Amount, defineEdit, isRefusal, listOf, placeFrom, record, refuse } from '@office/core'
import { Schema } from 'effect'
import { loadFormula } from '../../calculator/formula-text.ts'
import { colourRows, maskTouches, refreshColours } from '../../changing/filtered-colours.ts'
import { RowRuns } from '../../changing/runs.ts'
import { hereOf, within } from '../../changing/edit-parts.ts'
import { formatRuleWith, rebased } from '../../changing/follow-parts.ts'
import { hasNoLook, lookMissing, RuleInput, ruleFrom } from '../../changing/format-rule-input.ts'
import { RangeAddress, SheetName } from '../../changing/inputs.ts'
import { amount } from '../../changing/lasting.ts'
import { seedFrom } from '../../changing/new-keys.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { whyNotWorkedOut } from '../../changing/rule-input.ts'
import { rulesWithout } from '../../changing/rules-without.ts'
import { Touches } from '../../changing/touching.ts'
import { locate, locateSheet, type Located } from '../../changing/where.ts'
import { whyProtected } from '../../changing/writing.ts'
import { boxIn } from '../../model/boxes.ts'
import { Area, type StoredFormula } from '../../model/cell.ts'
import { RuleId, SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { FormatRule } from '../../model/sheet-parts.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'
import { smallest } from '../../model/extremes.ts'

const inOrder = (rules: readonly FormatRule[]): readonly FormatRule[] =>
  rules.toSorted((a, b) => a.priority - b.priority)
const formulasIn = (rules: readonly FormatRule[]): readonly (StoredFormula | undefined)[] =>
  rules.flatMap((r) => [...r.formulas, ...r.stops.map((s) => s.value)])
export const setConditionalFormats = defineEdit<WorkbookReader, Workbook>()({
  name: 'setConditionalFormats',
  version: 1,
  role: 'editor',
  says: 'Colour cells, or mark them with bars or icons, depending on what they hold. These rules take the place of the ones in that range, or of the one rule you name. Read objects Sheet1!@formats for rules or Sheet1!@formats:B2 for the resulting style',
  input: taking({
    range: Schema.optional(
      RangeAddress.annotate({ description: 'The cells. Left out only with "only", and then the rule keeps its cells' }),
    ),
    also: Schema.optional(
      Schema.Array(RangeAddress)
        .check(Schema.isMinLength(1), Schema.isMaxLength(200))
        .annotate({ description: 'More ranges of this sheet for the same rules' }),
    ),
    rules: Schema.optional(
      Schema.NullOr(Schema.Array(RuleInput).check(Schema.isMaxLength(100))).annotate({
        description: 'In order, the most important first. null takes all rules away',
      }),
    ),
    keepOthers: Schema.optional(
      Schema.Boolean.annotate({
        description: 'Say true to put these above the rules that are there already, and to keep those',
      }),
    ),
    only: Schema.optional(
      taking({
        sheet: SheetName,
        rule: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1)).annotate({
          description: 'Its number on the sheet, 1 for the most important',
        }),
      }).annotate({
        description:
          'Change only this rule. With "rules", one rule takes its place, and null deletes it. A rule without a "look" keeps the look it had. Without "rules", the rule stays as it is',
      }),
    ),
    place: Schema.optional(
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(1)).annotate({
        description: 'With "only": its new number on the sheet, 1 for the most important',
      }),
    ),
  }),
  stored: record({
    sheet: SheetId,
    area: Area,
    also: Schema.optional(listOf(Area)),
    rules: listOf(FormatRule),
    keepOthers: Schema.Boolean,
    refresh: Schema.optional(RowRuns),
    only: Schema.optional(
      record({ id: RuleId, areas: listOf(Area), gone: Schema.Boolean, place: Schema.optional(Amount) }),
    ),
  }),
  refuses: ['deleted', 'not_allowed', 'unsupported'],
  resolve: (book, { range, also, rules, keepOthers = false, only, place }, { ids }) => {
    const on = only === undefined ? undefined : locateSheet(book, only.sheet),
      one = on === undefined || isRefusal(on) ? undefined : inOrder(on.parts.formatRules)[(only?.rule ?? 0) - 1],
      [kept] = one?.areas ?? []
    if (isRefusal(on)) return on
    if (on !== undefined && (one === undefined || kept === undefined))
      return refuse(
        'invalid',
        `${on.name} has ${on.parts.formatRules.length} rules, so there is no rule ${only?.rule ?? 0}`,
      )
    if (only === undefined && (range === undefined || rules === undefined || place !== undefined))
      return refuse('invalid', 'Give "range" and "rules", or "only" with the number of one rule')
    if (only !== undefined && rules !== undefined && rules !== null && rules.length !== 1)
      return refuse('invalid', 'One rule can only become one rule')
    const asked = range === undefined ? undefined : locate(book, range),
      was = on === undefined || kept === undefined ? undefined : boxIn(on, kept),
      at =
        asked ??
        (on === undefined || kept === undefined || was === undefined
          ? undefined
          : { sheet: on, area: kept, box: was, whole: 'cells' as const }),
      seed = seedFrom(ids)
    if (isRefusal(at)) return at
    if (at === undefined) return refuse('invalid', 'The cells of that rule are gone')
    if (on !== undefined && on.id !== at.sheet.id)
      return refuse('invalid', 'A rule stays on its sheet. Make a new one on the other sheet')
    const more: Located[] = []
    for (const one of range === undefined ? [] : (also ?? [])) {
      const next = locate(book, one)
      if (isRefusal(next)) return next
      if (next.sheet.id !== at.sheet.id) return refuse('invalid', 'All ranges of a rule are on the same sheet')
      more.push(next)
    }
    const areas = [at.area, ...more.map((m) => m.area)]
    const first =
        smallest(
          at.sheet.parts.formatRules.map((r) => r.priority),
          1,
        ) - (rules?.length ?? 0),
      made: FormatRule[] = []
    for (const [i, rule] of (rules ?? []).entries()) {
      const next = ruleFrom(
        {
          book,
          at,
          id: one?.id ?? Schema.decodeUnknownSync(RuleId)(`e_${seed}f${i}`),
          priority: one?.priority ?? first + i,
        },
        rule,
      )
      if (isRefusal(next)) return next
      const bare = next.style !== undefined || hasNoLook.has(next.kind)
      if (!bare && one === undefined) return lookMissing()
      made.push(
        Schema.decodeUnknownSync(FormatRule)({
          ...next,
          areas,
          ...(bare || one?.style === undefined ? {} : { style: one.style }),
        }),
      )
    }
    const refresh = colourRows(at.sheet, [
      at.box,
      ...more.map((m) => m.box),
      ...(one?.areas ?? []).flatMap((a) => boxIn(at.sheet, a) ?? []),
    ])
    return {
      ...(refresh.length > 0 ? { refresh } : {}),
      sheet: at.sheet.id,
      area: at.area,
      ...(more.length === 0 ? {} : { also: more.map((m) => m.area) }),
      rules: made,
      keepOthers,
      ...(one === undefined
        ? {}
        : {
            only: {
              id: one.id,
              areas: range === undefined ? one.areas : areas,
              gone: rules === null,
              ...(place === undefined ? {} : { place: amount(place) }),
            },
          }),
    }
  },
  check: (book, { sheet, area, also = [], rules, only, refresh }) =>
    also.reduce<ReturnType<typeof missing> | undefined>(
      (no, a) => no ?? within(hereOf(book, sheet, a), 'That range', () => undefined),
      undefined,
    ) ??
    within(hereOf(book, sheet, area), 'That range', (here) =>
      only === undefined || here.sheet.parts.formatRules.some((r) => r.id === only.id)
        ? (saysNo(whyProtected(here.sheet, 'formatCells', 'changing formats')) ??
          (refresh === undefined ? undefined : saysNo(whyProtected(here.sheet, 'autoFilter', 'filtering'))) ??
          whyNotWorkedOut(book, sheet, formulasIn(rules)))
        : missing('That rule'),
    ),
  touches: (book, { sheet, area, also = [], rules, keepOthers, only, refresh }) => {
    const here = hereOf(book, sheet, area),
      touches = new Touches(book)
    if (here !== undefined) {
      const boxes =
        only === undefined
          ? [here.box, ...also.flatMap((a) => boxIn(here.sheet, a) ?? [])]
          : [...only.areas, ...(here.sheet.parts.formatRules.find((r) => r.id === only.id)?.areas ?? [])].flatMap(
              (a) => boxIn(here.sheet, a) ?? [],
            )
      if (refresh !== undefined) maskTouches(touches, here.sheet, refresh)
      touches.boxes(here.sheet, boxes, 'writes', 'format')
      touches.linksAndRules(here.sheet, boxes, only === undefined && keepOthers === true ? 'adds' : 'writes')
    }
    touches.formulas(
      sheet,
      formulasIn(rules).flatMap((f) => (f === undefined ? [] : [loadFormula(f)])),
    )
    return touches.done({ uses: placeFrom(sheet), what: 'existence' })
  },
  apply: (book, { sheet, area, also = [], rules, keepOthers, only, refresh }) =>
    undoable(book, (to) => {
      const here = hereOf(book, sheet, area),
        { formatRules } = to.sheet(sheet).parts,
        old = only === undefined ? undefined : formatRules.find((r) => r.id === only.id),
        [next] = rules
      if (here === undefined) return
      const put = (updated: readonly FormatRule[]): void => {
        to.part(sheet, 'formatRules', updated)
        if (refresh !== undefined) refreshColours(to, sheet, refresh)
      }
      if (only === undefined) {
        const holes = keepOthers ? [] : [here.box, ...also.flatMap((a) => boxIn(here.sheet, a) ?? [])]
        put([...rules, ...holes.reduce((left, box) => rulesWithout(to, sheet, left, box, formatRuleWith), formatRules)])
        return
      }
      if (old === undefined) return
      const [corner] = old.areas,
        was = corner === undefined ? undefined : boxIn(here.sheet, corner),
        by = {
          rows: here.box.fromRow - (was?.fromRow ?? here.box.fromRow),
          columns: here.box.fromColumn - (was?.fromColumn ?? here.box.fromColumn),
        }
      const changed = only.gone
        ? []
        : [
            {
              ...(next ??
                formatRuleWith(old, (f) => (f === undefined ? undefined : rebased(f, by, to.book, here.sheet)))),
              areas: only.areas,
              priority: old.priority,
            },
          ]
      if (only.place === undefined) {
        put(formatRules.flatMap((r) => (r.id === only.id ? changed : [r])))
        return
      }
      const others = inOrder(formatRules.filter((r) => r.id !== only.id)),
        all = [...others.slice(0, only.place - 1), ...changed, ...others.slice(only.place - 1)]
      put(all.map((r, i) => (r.priority === i + 1 ? r : { ...r, priority: amount(i + 1) })))
    }),
  example: {
    range: 'Revenue!D3:D7',
    rules: [{ when: 'value', is: 'lessThan', value: 0.12, look: { fill: '#FFC7CE', colour: '#9C0006' } }],
  },
})
