import type { PictureCutter } from '@office/draw'
import { refuse, type Refusal } from '@office/core'
import { BrokenXml, bytesOfText, NotAnOfficeFile } from '@office/ooxml'
import type { Scalar } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { readCsv, TooFarApart, writeCsv } from './csv.ts'
import { fileKinds, ordinaryFile } from './part-kinds.data.ts'
import { readWorkbook } from './read-workbook.ts'
import { saveSnapshot } from './snapshot.ts'
import { whatLeaves, type Copy, type NotCurrent } from './what-leaves.ts'
import { writeWorkbook } from './write-workbook.ts'

export interface Arrived { readonly snapshot: Uint8Array; readonly notes: readonly string[] }
export interface Left { readonly bytes: Uint8Array; readonly type: string; readonly ending: string; readonly notCurrent: readonly { readonly place: string; readonly state: NotCurrent['state']; readonly lastKnown?: string | number | boolean | null; readonly confirmable?: true; readonly formulaRemoved?: true; readonly noted: boolean }[] }
export const officeEndings = ['xlsx', 'xlsm', 'xltx', 'csv', 'tsv'] as const
const beforeEnding = (name: string): string => name.replace(/\.[^.]+$/, '')

export function arrive(bytes: Uint8Array, name: string): Arrived | Refusal {
  const title = beforeEnding(name), isPlain = /\.(csv|tsv|txt)$/i.test(name)
  try {
    if (isPlain) return { snapshot: saveSnapshot(readCsv(bytes, title)), notes: [] }
    const { book, notes } = readWorkbook(bytes, { title, zone: 'UTC' })
    return { snapshot: saveSnapshot(book), notes }
  } catch (problem) {
    if (problem instanceof NotAnOfficeFile) return refuse('invalid', problem.message)
    if (problem instanceof BrokenXml) return refuse('invalid', `${name} is damaged, so we cannot read it. ${problem.message}`)
    throw problem
  }
}
const plain = (value: Scalar): string | number | boolean | null => (value !== null && typeof value === 'object' ? value.error : value)
const listed = (all: readonly NotCurrent[], only?: SheetId): Left['notCurrent'] => all.filter((n) => only === undefined || n.sheet === only).map(({ place, state, lastKnown, formulaRemoved, noted, confirmable }) => ({ place, state, noted, ...(confirmable === true ? { confirmable } : {}), ...(lastKnown === undefined ? {} : { lastKnown: plain(lastKnown) }), ...(formulaRemoved ? { formulaRemoved } : {}) }))

export function leaveAsOffice(book: WorkbookReader, copy: Copy, now: string, cut?: PictureCutter, title?: string): Left {
  const { bytes, kind, notCurrent } = writeWorkbook(book, { copy, now, cut, title })
  return { bytes, ...fileKinds.get(kind ?? '') ?? ordinaryFile, notCurrent: listed(notCurrent) }
}
export function leaveAsCsv(book: WorkbookReader, sheet: SheetId): Left | Refusal<'too_large'> {
  try {
    return { bytes: bytesOfText(`\uFEFF${writeCsv(book, sheet)}`), type: 'text/csv; charset=utf-8', ending: 'csv', notCurrent: listed(whatLeaves(book, 'numbers').notCurrent, sheet) }
  } catch (problem) {
    if (problem instanceof TooFarApart) return refuse('too_large', problem.message)
    throw problem
  }
}
