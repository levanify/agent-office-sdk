import { taking, defineEdit, isRefusal, listOf, placeFrom, record, refuse, some, type Touch } from '@office/core'
import { Link } from '@office/draw'
import { Schema } from 'effect'
import { OldIsFine, LinksMayGo } from '../../changing/inputs.ts'
import { linkedTouches, putLinks, whyNotLinked } from '../../changing/linked-cells.ts'
import { mayGo } from '../../changing/cited-again.ts'
import { MayGo } from '../../changing/links-may-go.ts'
import {
  cellsOfReader,
  linksInstead,
  maximumMappings,
  outsideNamed,
  readersOf,
  stillUsed,
} from '../../changing/outside-books.ts'
import { BecameValues, whyNotFrozen } from '../../changing/became-values.ts'
import { putWrites } from '../../changing/put-writes.ts'
import { saysNo } from '../../changing/refusing.ts'
import { coming, Touches } from '../../changing/touching.ts'
import { Writes } from '../../changing/writes.ts'
import { whyNotWrite } from '../../changing/writing.ts'
import { everyCell } from '../../model/boxes.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { OutsideBook, type WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const setOutsideLinks = defineEdit<WorkbookReader, Workbook>()({
  name: 'setOutsideLinks',
  version: 1,
  role: 'editor',
  says: 'Decide about another workbook that formulas here use. Left alone, its numbers stay as they were saved. Point the cells to a file here instead, or turn the formulas into values',
  input: taking({
    workbook: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(300)).annotate({
      description: 'Its name, such as Budget.xlsx, or its number in formulas, such as 1 for [1]',
    }),
    become: Schema.Union([
      Schema.Literal('values'),
      taking({
        artifact: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200)),
        rangeMap: Schema.optional(
          Schema.Array(
            taking({
              from: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(256)),
              to: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(256)),
            }),
          ).check(Schema.isMinLength(1), Schema.isMaxLength(maximumMappings)),
        ),
      }),
    ]),
    oldIsFine: OldIsFine,
    linksMayGo: LinksMayGo,
  }),
  stored: record({
    outside: OutsideBook,
    values: listOf(record({ sheet: SheetId, writes: Writes })),
    links: listOf(Link),
    oldIsFine: Schema.Boolean,
    linksMayGo: MayGo,
  }),
  refuses: [
    'deleted',
    'not_allowed',
    'part_of_array',
    'part_of_sensitivity',
    'covered',
    'pivot',
    'linked',
    'unsupported',
    'unconfirmed',
    'missing_number',
    'mixed',
    'nothing_to_change',
  ],
  resolve: (book, { workbook, become, oldIsFine = false, linksMayGo = false }, context) => {
    const outside = outsideNamed(book, workbook)
    if (isRefusal(outside)) return outside
    const readers = readersOf(book, outside),
      links = become === 'values' ? [] : linksInstead(context, readers, become.artifact, oldIsFine, become.rangeMap)
    if (isRefusal(links)) return links
    if (readers.length === 0) return refuse('nothing_to_change', `No cell uses ${outside.name} any more`)
    const kept = new BecameValues(book),
      values =
        become === 'values'
          ? book.sheets.flatMap((sheet) => {
              const writes = readers
                .filter((r) => r.sheet.id === sheet.id)
                .flatMap((r) => cellsOfReader(r).map((s) => ({ ...s, content: kept.content(sheet, s) })))
              return writes.length === 0 ? [] : [{ sheet: sheet.id, writes }]
            })
          : []
    return {
      outside,
      values,
      links,
      oldIsFine,
      linksMayGo:
        mayGo(
          book,
          linksMayGo,
          readers.map((r) => ({ sheet: r.sheet, box: everyCell })),
          context.later,
        ).linksMayGo ?? false,
    }
  },
  check: (book, { values, links, oldIsFine, linksMayGo }) => {
    for (const { sheet, writes } of values) {
      const on = book.sheet(sheet),
        why = saysNo(
          whyNotWrite(book, sheet, writes, { linksMayGo }) ??
            (on === undefined ? undefined : whyNotFrozen(on, writes, oldIsFine)),
        )
      if (why !== undefined) return why
    }
    return whyNotLinked(book, links, linksMayGo)
  },
  touches: (book, { values, links }) => {
    const touches = new Touches(book),
      about: Touch = { writes: placeFrom('outside'), what: 'content' }
    for (const { sheet, writes } of values)
      touches.contents(
        sheet,
        writes.map((w) => coming(w.row, w.column, w.content)),
      )
    const all: readonly Touch[] = [
      about,
      ...touches.done(about),
      ...(links.length === 0 ? [] : linkedTouches(book, links)),
    ]
    return some(all) ?? [about]
  },
  apply: (book, { outside, values, links }) =>
    undoable(book, (to) => {
      for (const { sheet, writes } of values) putWrites(to, sheet, writes)
      putLinks(to, links)
      if (!stillUsed(book, outside)) to.outside(book.outside.filter((o) => o.number !== outside.number))
    }),
  example: { workbook: 'Budget.xlsx', become: 'values' },
})
