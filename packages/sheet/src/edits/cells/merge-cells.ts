import { taking, defineEdit, isRefusal, placeFrom, record } from '@office/core'
import { Schema } from 'effect'
import { hereOf, within } from '../../changing/edit-parts.ts'
import { LinksMayGo, RangeAddress } from '../../changing/inputs.ts'
import { mayGo } from '../../changing/cited-again.ts'
import {
  emptiedBy,
  mergeInto,
  mergeReasons,
  mergesOver,
  mergeSpots,
  splitIn,
  whyNotMerge,
} from '../../changing/merging.ts'
import { saysNo } from '../../changing/refusing.ts'
import { coming, Touches } from '../../changing/touching.ts'
import { locate } from '../../changing/where.ts'
import { MayGo } from '../../changing/links-may-go.ts'
import { Area } from '../../model/cell.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const mergeCells = defineEdit<WorkbookReader, Workbook>()({
  name: 'mergeCells',
  version: 1,
  role: 'editor',
  says: 'Make one cell of several, or split it again. Only the first content stays',
  input: taking({
    range: RangeAddress,
    how: Schema.optional(
      Schema.Literals(['merge', 'across', 'split']).annotate({
        description: 'across makes one cell of each row. Without how, the range becomes one cell',
      }),
    ),
    contentMayGo: Schema.optional(
      Schema.Boolean.annotate({ description: 'Say true if content in the other cells may be lost or move' }),
    ),
    linksMayGo: LinksMayGo,
  }),
  stored: record({
    sheet: SheetId,
    area: Area,
    how: Schema.Literals(['merge', 'across', 'split']),
    contentMayGo: Schema.optional(Schema.Boolean),
    linksMayGo: Schema.optional(MayGo),
  }),
  refuses: mergeReasons,
  resolve: (book, { range, how = 'merge', contentMayGo, linksMayGo }, { later }) => {
    const found = locate(book, range)
    return isRefusal(found)
      ? found
      : {
          sheet: found.sheet.id,
          area: found.area,
          how,
          ...(contentMayGo === true ? { contentMayGo } : {}),
          ...mayGo(book, linksMayGo, [found], later),
        }
  },
  check: (book, { sheet, area, how, contentMayGo, linksMayGo }) =>
    within(hereOf(book, sheet, area), 'That range', (here) =>
      saysNo(whyNotMerge(book, here, how, { contentMayGo, linksMayGo })),
    ),
  touches: (book, { sheet, area, how }) => {
    const here = hereOf(book, sheet, area),
      touches = new Touches(book)
    if (here !== undefined) {
      touches.boxes(here.sheet, [here.box, ...mergesOver(here)], 'writes', 'format')
      touches.boxes(here.sheet, emptiedBy(here, how), 'writes', 'content')
      if (how === 'across') touches.boxes(here.sheet, [here.box], 'uses', 'existence')
      if (how !== 'split')
        touches.contents(
          sheet,
          mergeSpots(here, how).map((s) => coming(s.row, s.column, undefined)),
        )
    }
    return touches.done({ uses: placeFrom(sheet), what: 'existence' })
  },
  apply: (book, { sheet, area, how }) =>
    undoable(book, (to) => {
      const here = hereOf(book, sheet, area)
      if (here !== undefined) {
        if (how === 'split') splitIn(to, sheet, here.box)
        else mergeInto(to, here, how)
      }
    }),
  example: { range: 'Revenue!F5:G6', how: 'merge' },
})
