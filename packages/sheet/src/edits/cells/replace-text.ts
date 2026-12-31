import { mayGo } from '../../changing/cited-again.ts'
import { MayGo } from '../../changing/links-may-go.ts'
import { addAll } from '../../model/extremes.ts'
import { areaName } from '../../model/place.ts'
import { taking, byDefault, defineEdit, isRefusal, listOf, placeFrom, record, refuse } from '@office/core'
import { Schema } from 'effect'
import { storeFormula, writeFormula } from '../../calculator/formula-text.ts'
import { filledIn, type Here } from '../../changing/edit-parts.ts'
import { replaced, replacedRich, startsOf } from '../../changing/finding.ts'
import { LinksMayGo, RangeAddress } from '../../changing/inputs.ts'
import { lastingScalar } from '../../changing/lasting.ts'
import { putWrites } from '../../changing/put-writes.ts'
import { saysNo } from '../../changing/refusing.ts'
import { coming, Touches } from '../../changing/touching.ts'
import { formulaFrom, locate } from '../../changing/where.ts'
import { refusingFormulas } from '../../changing/new-formulas.ts'
import { Writes, type Write } from '../../changing/writes.ts'
import { spotName, whyNotWrite } from '../../changing/writing.ts'
import { everyCell } from '../../model/boxes.ts'
import { holdsCells } from '../../model/holds-cells.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const replaceText = defineEdit<WorkbookReader, Workbook>()({
  name: 'replaceText',
  version: 1,
  role: 'editor',
  says: 'Find words in the text of cells and replace them. Numbers, notes, comments and the names of sheets stay',
  input: taking({
    find: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(10_000)),
    replacement: Schema.String.check(Schema.isMaxLength(32_767)),
    in: Schema.optional(
      Schema.Array(RangeAddress)
        .check(Schema.isMinLength(1), Schema.isMaxLength(500))
        .annotate({ description: 'Sheets or cells. Left out means the whole workbook' }),
    ),
    matchCase: byDefault(Schema.Boolean, true),
    wholeWords: byDefault(Schema.Boolean, false),
    formulas: Schema.optional(
      Schema.Literals(['change', 'leave']).annotate({
        description: 'What happens to formulas that hold the words. Without this, they make the edit stop',
      }),
    ),
    linksMayGo: LinksMayGo,
  }),
  stored: record({ sheets: listOf(record({ sheet: SheetId, writes: Writes })), linksMayGo: Schema.optional(MayGo) }),
  refuses: [
    'deleted',
    'not_allowed',
    'part_of_array',
    'part_of_sensitivity',
    'covered',
    'pivot',
    'linked',
    'unsupported',
    'would_change_formulas',
  ],
  resolve: (book, { find, replacement, in: places, matchCase, wholeWords, formulas, linksMayGo }, { later }) => {
    const where: Here[] = [],
      selected = new Set<string>(),
      sheets = new Map<SheetId, Map<string, Write>>(),
      inFormulas: string[] = [],
      refused = refusingFormulas(book, later),
      finding = { find, matchCase, wholeWords }
    for (const place of places ?? []) {
      const found = locate(book, place)
      if (isRefusal(found)) return found
      const key = areaName(found.sheet.id, found.area)
      if (selected.has(key)) return refuse('invalid', `${place} is named twice`)
      selected.add(key)
      where.push(found)
    }
    if (places === undefined)
      addAll(
        where,
        book.sheets.filter((sheet) => holdsCells(book, sheet)).map((sheet) => ({ sheet, box: everyCell })),
      )
    for (const { sheet, box } of where)
      for (const { row, column, at } of filledIn(sheet, box)) {
        const cell = sheet.cell(row, column),
          writes = sheets.get(sheet.id) ?? new Map<string, Write>()
        if (cell === undefined || cell.spilledFrom !== undefined) continue
        sheets.set(sheet.id, writes)
        const put = (content: Write['content']): void => {
          writes.set(`${row}/${column}`, { row, column, content })
        }
        if (cell.formula === undefined) {
          const starts = typeof cell.typed === 'string' ? startsOf(cell.typed, finding) : []
          if (typeof cell.typed !== 'string' || starts.length === 0) continue
          const text = replaced(cell.typed, starts, find.length, replacement)
          put(
            text === ''
              ? {}
              : {
                  typed: lastingScalar(text),
                  ...(cell.rich === undefined
                    ? {}
                    : { rich: replacedRich(cell.rich, starts, find.length, replacement) }),
                },
          )
          continue
        }
        const text =
            cell.formula.kind === 'data_table'
              ? ''
              : `=${writeFormula(cell.formula, { book, sheet, row: at.row, column: at.column })}`,
          starts = startsOf(text, finding)
        if (starts.length === 0 || formulas === 'leave') continue
        inFormulas.push(spotName(sheet, { row, column }))
        if (formulas === undefined) continue
        const next = formulaFrom(book, replaced(text, starts, find.length, replacement), {
            sheet: sheet.id,
            row,
            column,
          }),
          wrong = isRefusal(next) ? next : refused(next, sheet.id)
        if (wrong !== undefined)
          return refuse(wrong.refused, `${spotName(sheet, { row, column })} cannot be changed. ${wrong.message}`)
        if (!isRefusal(next))
          put({
            formula: storeFormula({
              ...next,
              kind: cell.formula.kind === 'array' ? 'array' : next.kind,
              area: cell.formula.area,
            }),
          })
      }
    if (inFormulas.length > 0 && formulas === undefined)
      return refuse(
        'would_change_formulas',
        `${inFormulas.length} formulas hold "${find}", such as ${inFormulas[0] ?? ''}. Add "formulas": "leave" to change only text, or "formulas": "change" to change them too`,
      )
    const list = [...sheets].flatMap(([sheet, writes]) =>
      writes.size === 0 ? [] : [{ sheet, writes: [...writes.values()] }],
    )
    if (list.length === 0)
      return refuse(
        'invalid',
        `"${find}" is in no text ${places === undefined ? 'in this workbook' : 'in those cells'}`,
      )
    return { sheets: list, ...mayGo(book, linksMayGo, where, later) }
  },
  check: (book, { sheets, linksMayGo }) => {
    for (const { sheet, writes } of sheets) {
      const why = saysNo(whyNotWrite(book, sheet, writes, { linksMayGo }))
      if (why !== undefined) return why
    }
    return undefined
  },
  touches: (book, { sheets }) => {
    const touches = new Touches(book)
    for (const { sheet, writes } of sheets)
      touches.contents(
        sheet,
        writes.map((w) => coming(w.row, w.column, w.content)),
      )
    return touches.done({ uses: placeFrom(sheets[0]?.sheet ?? 'sheetnames'), what: 'existence' })
  },
  apply: (book, { sheets }) =>
    undoable(book, (to) => {
      for (const { sheet, writes } of sheets) putWrites(to, sheet, writes)
    }),
  example: { find: 'Revenue', replacement: 'Sales', matchCase: true, wholeWords: false, formulas: 'leave' },
})
