import { areaName, placeOfArea } from '../../model/place.ts'
import { taking, defineEdit, isRefusal, listOf, placeFrom, record, refuse } from '@office/core'
import { Schema } from 'effect'
import { hereOf } from '../../changing/edit-parts.ts'
import { RangeAddress, SheetName } from '../../changing/inputs.ts'
import { seedFrom } from '../../changing/new-keys.ts'
import { lockedWith, opens } from '../../changing/password-hash.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { restyle, tooLarge } from '../../changing/restyle.ts'
import { sheetSaid } from '../../changing/sheet-inputs.ts'
import { locate } from '../../changing/where.ts'
import { whyNoCells } from '../../changing/writing.ts'
import { Area } from '../../model/cell.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { Protection, protections } from '../../model/sheet-parts.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const protectSheet = defineEdit<WorkbookReader, Workbook>()({
  name: 'protectSheet',
  version: 1,
  role: 'editor',
  says: 'Protect a sheet, so that locked cells cannot be changed, or take the protection off',
  input: taking({
    sheet: SheetName,
    on: Schema.Boolean,
    password: Schema.optional(
      Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(255)).annotate({
        description:
          'To take a protection off, the password it was made with. We keep only what Excel needs to check it',
      }),
    ),
    editable: Schema.optional(
      Schema.Union([RangeAddress, Schema.Array(RangeAddress).check(Schema.isMaxLength(200))]).annotate({
        description: 'Cells that stay open. All others are locked unless their style says otherwise',
      }),
    ),
    allowed: Schema.optional(
      Schema.Array(Schema.Literals(protections)).annotate({
        description:
          'What else people may still do. A list that names neither selectLockedCells nor selectUnlockedCells stops people choosing cells',
      }),
    ),
  }),
  stored: record({ sheet: SheetId, protection: Schema.NullOr(Protection), editable: listOf(Area) }),
  refuses: ['deleted', 'not_allowed', 'wrong_password', 'unsupported'],
  resolve: (book, { sheet, on, password, editable = [], allowed }, { ids }) => {
    const id = sheetSaid(book, sheet),
      now = isRefusal(id) ? undefined : book.sheet(id),
      areas: Area[] = [],
      usual: Protection['allowed'] = ['selectLockedCells', 'selectUnlockedCells'],
      old = now?.parts.protection ?? null,
      open = old === null ? 'yes' : opens(old.kept, password)
    if (isRefusal(id)) return id
    if (open === 'unknown')
      return refuse('unsupported', 'This protection was made in a way that only Excel can open. Take it off in Excel')
    if (open === 'no')
      return refuse(
        'wrong_password',
        password === undefined
          ? 'This sheet is protected with a password. Give it to change the protection'
          : 'That is not the password of this protection',
      )
    if (allowed !== undefined && new Set(allowed).size !== allowed.length)
      return refuse('invalid', 'Name each allowed action only once')
    if (!on && (editable.length > 0 || (allowed?.length ?? 0) > 0))
      return refuse('invalid', 'Leave out editable ranges and allowed actions when taking protection off')
    for (const range of typeof editable === 'string' ? [editable] : editable) {
      const found = locate(book, range)
      if (isRefusal(found)) return found
      if (found.sheet.id !== id) return refuse('invalid', `${range} is on another sheet`)
      if (tooLarge(found.sheet, found.box))
        return refuse('invalid', 'Unlock at most 2,000,000 cells in one range or name whole columns')
      areas.push(found.area)
    }
    if (new Set(areas.map((area) => areaName(id, area))).size !== areas.length)
      return refuse('invalid', 'Name each editable range only once')
    return {
      sheet: id,
      editable: areas,
      protection: on
        ? {
            allowed: allowed ?? usual,
            ...(password === undefined ? {} : { kept: lockedWith(password, `${seedFrom(ids)}${ids.next()}`) }),
          }
        : null,
    }
  },
  check: (book, { sheet, editable }) => {
    const on = book.sheet(sheet)
    if (on === undefined) return missing('That sheet')
    for (const area of editable) {
      const here = hereOf(book, sheet, area)
      if (here === undefined) return missing('That editable range')
      if (tooLarge(on, here.box)) return refuse('not_allowed', 'That editable range has grown past 2,000,000 cells')
    }
    return saysNo(whyNoCells(book, on))
  },
  touches: (_book, { sheet, editable }) => [
    { writes: placeFrom(`${sheet}/protection`), what: 'content' },
    { uses: placeFrom(sheet), what: 'existence' },
    ...editable.map((area) => ({ writes: placeOfArea(sheet, area), what: 'format' as const })),
  ],
  apply: (book, { sheet, protection, editable }) =>
    undoable(book, (to) => {
      for (const area of editable) {
        const here = hereOf(book, sheet, area)
        if (here !== undefined) restyle(to, sheet, here.box, { locked: false })
      }
      to.part(sheet, 'protection', protection)
    }),
  example: { sheet: 'Revenue', on: true, editable: 'Revenue!B3:C6', allowed: ['formatCells'] },
})
