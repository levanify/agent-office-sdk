import { isRefusal, type CameBack } from '@office/core'
import { atNine, done, openSheet, type OpenSheet } from '../changing/on-the-rich-workbook.ts'
import { doing, type Asked } from '../changing/trying-edits.ts'
import { opened, written } from '../file/made-file.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import type { Copy } from '../file/what-leaves.ts'
import { cameBack } from '../public.ts'
import { savedByExcel, type Habits } from './excel-saves.ts'

export interface Trip { readonly told: CameBack; readonly after: OpenSheet; readonly came: Uint8Array; readonly mine: Uint8Array }
export function brought(mine: Uint8Array, gave: Uint8Array, came: Uint8Array, first = 'q'): Trip {
  let n = 0
  const told = cameBack({ mine, gave, came, name: 'Book.xlsx', now: '2026-12-19T10:00:00.000Z', ids: { next: () => `${first}${++n}` } })
  if (isRefusal(told)) throw new Error(told.message)
  const after = openSheet(mine)
  if (told.edits.length > 0) done(after.accept(told.edits, atNine, {}, 'undo'))
  return { told, after, came, mine }
}
export interface Wishes { readonly copy?: Copy; readonly habits?: Habits; readonly save?: (bytes: Uint8Array) => Uint8Array }
export function editedInExcel(file: OpenSheet, edits: readonly Asked[], { copy = 'full', habits = {}, save = (bytes) => savedByExcel(bytes, habits) }: Wishes = {}): Trip {
  const mine = file.save(), gave = written(file.reader, copy).bytes, there = doing(openSheet(saveSnapshot(opened(gave))), ...edits)
  return brought(mine, gave, save(written(there.reader).bytes))
}
