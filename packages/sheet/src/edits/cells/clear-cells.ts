import { taking, defineEdit, isRefusal, placeFrom, record } from '@office/core'
import { Schema } from 'effect'
import { clearCellsIn, clearing } from '../../changing/clearing.ts'
import { putWrites } from '../../changing/put-writes.ts'
import { withoutSpaces } from '../../changing/spare-spaces.ts'
import { hereOf, within } from '../../changing/edit-parts.ts'
import { LinksMayGo, RangeAddress } from '../../changing/inputs.ts'
import { mayGo } from '../../changing/cited-again.ts'
import { MayGo } from '../../changing/links-may-go.ts'
import { saysNo } from '../../changing/refusing.ts'
import { coming, Touches } from '../../changing/touching.ts'
import { locate } from '../../changing/where.ts'
import { whyLocked, whyNotWrite, writeReasons } from '../../changing/writing.ts'
import { Area } from '../../model/cell.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const cleared = ['content', 'spaces', 'formats', 'notes', 'hyperlinks', 'everything'] as const
export const clearCells = defineEdit<WorkbookReader, Workbook>()({
  name: 'clearCells',
  version: 1,
  role: 'editor',
  says: 'Empty cells. The cells stay where they are',
  input: taking({
    range: RangeAddress,
    what: Schema.optional(
      Schema.Literals(cleared).annotate({
        description: 'content is the default, and keeps the look. spaces does what TRIM does to typed text, in place',
      }),
    ),
    linksMayGo: LinksMayGo,
  }),
  stored: record({ sheet: SheetId, area: Area, what: Schema.Literals(cleared), linksMayGo: Schema.optional(MayGo) }),
  refuses: writeReasons,
  resolve: (book, { range, what = 'content', linksMayGo }, { later }) => {
    const found = locate(book, range)
    return isRefusal(found)
      ? found
      : { sheet: found.sheet.id, area: found.area, what, ...mayGo(book, linksMayGo, [found], later) }
  },
  check: (book, { sheet, area, what, linksMayGo }) =>
    within(hereOf(book, sheet, area), 'That range', (here) => {
      if (what === 'spaces') return saysNo(whyNotWrite(book, sheet, withoutSpaces(book, here), { linksMayGo }))
      const spots = clearing(here)
      return saysNo(
        what === 'content' || what === 'everything'
          ? whyNotWrite(book, sheet, spots, { linksMayGo })
          : whyLocked(book, here.sheet, spots, what === 'formats' ? 'formatCells' : undefined),
      )
    }),
  touches: (book, { sheet, area, what }) => {
    const here = hereOf(book, sheet, area),
      touches = new Touches(book)
    if (here !== undefined) {
      if (what === 'spaces')
        touches.contents(
          sheet,
          withoutSpaces(book, here).map((w) => coming(w.row, w.column, w.content)),
        )
      if (what === 'content' || what === 'everything') {
        touches.contents(
          sheet,
          clearing(here).map((s) => coming(s.row, s.column, undefined)),
        )
        touches.boxes(here.sheet, [here.box], 'writes', 'content')
        touches.boxes(here.sheet, [here.box], 'uses', 'existence')
      }
      if (what === 'formats' || what === 'everything') {
        touches.boxes(here.sheet, [here.box], 'writes', 'format')
        touches.boxes(here.sheet, [here.box], 'writes', 'meaning')
      }
      if (what === 'notes' || what === 'everything') touches.notes(here.sheet, [here.box])
      if (what === 'hyperlinks') touches.boxes(here.sheet, [here.box], 'writes', 'format')
      if (what === 'hyperlinks' || what === 'formats' || what === 'everything')
        touches.linksAndRules(here.sheet, [here.box])
    }
    return touches.done({ uses: placeFrom(sheet), what: 'existence' })
  },
  apply: (book, { sheet, area, what }) =>
    undoable(book, (to) => {
      const here = hereOf(book, sheet, area)
      if (here === undefined) return
      if (what === 'spaces') putWrites(to, sheet, withoutSpaces(to.book, here))
      else clearCellsIn(to, sheet, here.box, what)
    }),
  example: { range: 'Revenue!B5:C6' },
})
