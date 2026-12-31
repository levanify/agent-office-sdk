import { taking, defineEdit, isRefusal, record, refuse, UserText, type NonEmpty, type Touch } from '@office/core'
import { mayOpen } from '@office/draw'
import { Schema } from 'effect'
import { clearCellsIn } from '../../changing/clearing.ts'
import { hereOf, spotsIn, within } from '../../changing/edit-parts.ts'
import { RangeAddress } from '../../changing/inputs.ts'
import { amount, words } from '../../changing/lasting.ts'
import { putWrites } from '../../changing/put-writes.ts'
import { saysNo } from '../../changing/refusing.ts'
import { coming, Touches } from '../../changing/touching.ts'
import { locate } from '../../changing/where.ts'
import { nameOf, whyNotWrite, whyProtected, writeReasons } from '../../changing/writing.ts'
import { cellsIn } from '../../model/boxes.ts'
import { Area } from '../../model/cell.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { placeOfArea, placeOfCell } from '../../model/place.ts'
import { CellLink } from '../../model/sheet-parts.ts'
import type { CellStyle } from '../../model/style.ts'
import type { SheetReader, WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const linkColour = 10,
  most = 1_000
const isEmpty = (sheet: SheetReader, area: Area): boolean => {
  const cell = sheet.cell(area.fromRow, area.fromColumn)
  return cell === undefined || (cell.typed === null && cell.formula === undefined && cell.spilledFrom === undefined)
}
const mayShow = (sheet: SheetReader, area: Area): boolean =>
  isEmpty(sheet, area) || sheet.cell(area.fromRow, area.fromColumn)?.spilledFrom !== undefined
const looksLinked = ({ font }: CellStyle): boolean =>
  font.underline === 'single' && font.colour !== undefined && 'theme' in font.colour && font.colour.theme === linkColour
export const setHyperlink = defineEdit<WorkbookReader, Workbook>()({
  name: 'setHyperlink',
  version: 1,
  role: 'editor',
  says: 'Make cells lead to a web page, an email address or a place in this file. Say to: null to take the link away. An empty cell shows the address as its text',
  input: taking({
    at: RangeAddress,
    to: Schema.optional(
      Schema.NullOr(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000))).annotate({
        description: 'https://..., mailto:... or tel:...',
      }),
    ),
    place: Schema.optional(
      Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000)).annotate({
        description: 'A place in this file instead, such as Revenue!C12, or a name',
      }),
    ),
    tip: Schema.optional(
      Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(255)).annotate({
        description: 'What shows when somebody points at it',
      }),
    ),
  }),
  stored: record({
    sheet: SheetId,
    area: Area,
    link: Schema.NullOr(record({ to: UserText, inside: Schema.Boolean, tip: Schema.optional(UserText) })),
    shows: Schema.optional(UserText),
  }),
  refuses: writeReasons,
  resolve: (book, { at, to, place, tip }) => {
    const found = locate(book, at)
    if (isRefusal(found)) return found
    if (cellsIn(found.box) > most) return refuse('invalid', `A link goes on at most ${most} cells at a time`)
    if ((to === undefined) === (place === undefined))
      return refuse(
        'invalid',
        'Say either "to", for a web page or an email address, or "place", for a place in this file',
      )
    const here = { sheet: found.sheet.id, area: found.area }
    if (to === null) return { ...here, link: null }
    const target =
      place === undefined
        ? undefined
        : book.names.some((n) => n.name.toLowerCase() === place.toLowerCase())
          ? place
          : locate(book, place)
    if (isRefusal(target)) return target
    if (to !== undefined && !mayOpen(to))
      return refuse(
        'invalid',
        'A link leads to a web page, an email address or a telephone number, such as https://example.com/. Others could run something',
      )
    const leads =
      target === undefined ? (to ?? '') : typeof target === 'string' ? target : nameOf(target.sheet, target.box)
    return {
      ...here,
      link: { to: words(leads), inside: target !== undefined, ...(tip === undefined ? {} : { tip: words(tip) }) },
      ...(isEmpty(found.sheet, found.area) ? { shows: words(leads.replace(/^mailto:/i, '')) } : {}),
    }
  },
  check: (book, { sheet, area, shows }) =>
    within(hereOf(book, sheet, area), 'That cell', (here) =>
      saysNo(
        whyProtected(here.sheet, 'insertHyperlinks', 'changing links') ??
          (shows === undefined
            ? undefined
            : whyNotWrite(book, sheet, [{ row: area.fromRow, column: area.fromColumn }])),
      ),
    ),
  touches: (book, { sheet, area, shows }): NonEmpty<Touch> => {
    const touches = new Touches(book),
      here = hereOf(book, sheet, area)
    if (here !== undefined) touches.linksAndRules(here.sheet, [here.box])
    if (shows !== undefined) touches.contents(sheet, [coming(area.fromRow, area.fromColumn, { typed: shows })])
    return [
      { writes: placeOfArea(sheet, area), what: 'format' },
      ...touches.done({ uses: placeOfCell(sheet, area.fromRow, area.fromColumn), what: 'existence' }),
    ]
  },
  apply: (book, { sheet, area, link, shows }) =>
    undoable(
      book,
      (to) => {
        const here = hereOf(book, sheet, area)
        if (here === undefined) return
        clearCellsIn(to, sheet, here.box, 'hyperlinks')
        if (link !== null)
          to.part(sheet, 'links', [
            ...to.sheet(sheet).parts.links,
            Schema.decodeUnknownSync(CellLink)({ area, ...link }),
          ])
        if (shows !== undefined && mayShow(here.sheet, area))
          putWrites(to, sheet, [{ row: area.fromRow, column: area.fromColumn, content: { typed: shows } }])
        for (const { row, column } of spotsIn(here.sheet, here.box)) {
          const now = book.style(here.sheet.cell(row, column)?.style ?? 0),
            { font } = now
          if (link !== null)
            to.style(
              sheet,
              row,
              column,
              book.numberOfStyle({
                ...now,
                font: { ...font, underline: 'single', colour: { theme: amount(linkColour) } },
              }),
            )
          else if (looksLinked(now))
            to.style(
              sheet,
              row,
              column,
              book.numberOfStyle({ ...now, font: { ...font, underline: 'none', colour: { theme: amount(1) } } }),
            )
        }
      },
      { origin: 'setHyperlink' },
    ),
  example: { at: 'Revenue!A8', to: 'https://example.com/report' },
})
