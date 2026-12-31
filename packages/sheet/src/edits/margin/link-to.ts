import { Schema } from 'effect'
import { defineEdit, isRefusal, listOf, record, refuse, UserText } from '@office/core'
import { Link, linkFrom, newLink } from '@office/draw'
import { LinkCells, linkedTouches, putLinks, sourceCells, whyNotLinked } from '../../changing/linked-cells.ts'
import { mayGo } from '../../changing/cited-again.ts'
import { MayGo } from '../../changing/links-may-go.ts'
import { locateCell } from '../../changing/where.ts'
import { writeReasons } from '../../changing/writing.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { areaName } from '../../model/place.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'
const readUserText = Schema.decodeUnknownSync(UserText)

export const linkTo = defineEdit<WorkbookReader, Workbook>()({
  name: 'linkTo',
  version: 1,
  role: 'editor',
  says: 'Put numbers of another file in cells, and keep the connection to them',
  input: LinkCells,
  stored: record({ links: listOf(Link), linksMayGo: Schema.optional(MayGo) }),
  refuses: writeReasons,
  resolve: (book, { at, address, linksMayGo, ...asked }, context) => {
    const target = locateCell(book, at),
      cells = sourceCells(address),
      links: Link[] = []
    if (isRefusal(target)) return target
    if (isRefusal(cells)) return cells
    for (const { row, column, address: from } of cells) {
      const r = target.sheet.rows.keyAt(target.box.fromRow + row),
        c = target.sheet.columns.keyAt(target.box.fromColumn + column)
      if (r === undefined || c === undefined) return refuse('invalid', 'The numbers do not fit there')
      const link = linkFrom(context, {
        ...asked,
        id: newLink(context.ids),
        at: readUserText(areaName(target.sheet.id, { fromRow: r, toRow: r, fromColumn: c, toColumn: c }, 'cells')),
        address: from,
      })
      if (isRefusal(link)) return link
      links.push(link)
    }
    const last = cells.at(-1) ?? { row: 0, column: 0 }
    return {
      links,
      ...mayGo(
        book,
        linksMayGo,
        [
          {
            sheet: target.sheet,
            box: { ...target.box, toRow: target.box.fromRow + last.row, toColumn: target.box.fromColumn + last.column },
          },
        ],
        context.later,
      ),
    }
  },
  check: (book, { links, linksMayGo = false }) => whyNotLinked(book, links, linksMayGo),
  touches: (book, { links }) => linkedTouches(book, links),
  apply: (book, { links }) =>
    undoable(book, (to) => {
      putLinks(to, links)
    }),
  example: { at: 'Revenue!F8', artifact: 'a_1', address: 'Model!C12' },
})
