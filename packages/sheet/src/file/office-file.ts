import { Result } from 'effect'
import { pivotsLeftAsValues } from './pivots-left-as-values.ts'
import { readXlsb } from './read-xlsb.ts'
import { readXls } from './read-xls.ts'
import { readOds } from './read-ods.ts'
import { scenarioProblem } from './scenarios.ts'
import type { PictureCutter } from '@office/draw'
import { delimitedBytes } from './csv-text.ts'
import {
  readAs,
  type DelimitedInput,
  type DelimitedOutput,
  delimitedInput,
  delimitedOutput,
  fileFormats,
  refuse,
  type Refusal,
} from '@office/core'
import { BrokenXml, NotAnOfficeFile } from '@office/ooxml'
import { pivotsOn } from '../model/pivot-status.ts'
import { pictureIn, type Scalar } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { readCsv, TooFarApart, writeCsv } from './csv.ts'
import { fileKinds, ordinaryFile } from './part-kinds.data.ts'
import { readWorkbook } from './read-workbook.ts'
import { saveSnapshot } from './snapshot.ts'
import { picturesLeftOut, whatLeaves, type Copy, type NotCurrent } from './what-leaves.ts'
import { writeWorkbook } from './write-workbook.ts'

export interface Arrived {
  readonly snapshot: Uint8Array
  readonly notes: readonly string[]
}
export interface Left {
  readonly notes?: readonly string[]
  readonly bytes: Uint8Array
  readonly type: string
  readonly ending: string
  readonly notCurrent: readonly {
    readonly place: string
    readonly state: NotCurrent['state']
    readonly lastKnown?: string | number | boolean | null
    readonly confirmable?: true
    readonly formulaRemoved?: true
    readonly noted: boolean
  }[]
}
export const officeEndings = fileFormats.spreadsheet.endings
const beforeEnding = (name: string): string => name.replace(/\.[^.]+$/, '')

export function arrive(bytes: Uint8Array, name: string, settings?: DelimitedInput): Arrived | Refusal {
  const title = beforeEnding(name),
    isPlain = /\.(csv|tsv|txt)$/i.test(name)
  try {
    if (settings !== undefined && (!isPlain || Result.isFailure(readAs(delimitedInput, settings))))
      return refuse('invalid', 'Choose delimited settings only for a text worksheet upload')
    if (isPlain)
      return {
        snapshot: saveSnapshot(readCsv(bytes, title, /\.tsv$/i.test(name) ? '\t' : undefined, settings)),
        notes: [],
      }
    const { book, notes } = /\.xlsb$/i.test(name)
      ? readXlsb(bytes, title)
      : /\.xls$/i.test(name)
        ? readXls(bytes, title)
        : /\.ods$/i.test(name)
          ? readOds(bytes, title)
          : readWorkbook(bytes, { title, zone: 'UTC' })
    return { snapshot: saveSnapshot(book), notes }
  } catch (problem) {
    if (problem instanceof NotAnOfficeFile) return refuse('invalid', problem.message)
    if (problem instanceof BrokenXml)
      return refuse('invalid', `${name} is damaged, so we cannot read it. ${problem.message}`)
    throw problem
  }
}
const plain = (value: Scalar): string | number | boolean | null =>
  value !== null && typeof value === 'object' ? value.error : value
const listed = (all: readonly NotCurrent[], only?: SheetId): Left['notCurrent'] =>
  all
    .filter((n) => only === undefined || n.sheet === only)
    .map(({ place, state, lastKnown, formulaRemoved, noted, confirmable }) => ({
      place,
      state,
      noted,
      ...(confirmable === true ? { confirmable } : {}),
      ...(lastKnown === undefined ? {} : { lastKnown: plain(lastKnown) }),
      ...(formulaRemoved ? { formulaRemoved } : {}),
    }))

export function leaveAsOffice(
  book: WorkbookReader,
  copy: Copy,
  now: string,
  cut?: PictureCutter,
  title?: string,
  tidy?: () => void,
): Left | Refusal {
  if (book.sheets.some((sheet) => (sheet.parts.rangePolicies?.length ?? 0) > 0))
    return refuse(
      'unsupported',
      'Office files cannot retain organization range permissions. Save the native workbook or ask the owner to remove those rules first',
    )
  if (copy === 'full' || copy === 'refresh')
    for (const sheet of book.sheets) {
      const problem = scenarioProblem(sheet)
      if (problem !== undefined) return refuse('unsupported', problem)
      for (const pivot of pivotsOn(book, sheet)) {
        if (pivot.state !== 'current')
          return refuse(
            'unconfirmed',
            `Refresh the pivot at ${pivot.at} with setPivot and only that "at", or remove it, before exporting, or choose a clean or numbers-only copy to keep the values it shows now`,
          )
        if (pivot.nativeProblem !== undefined)
          return refuse(
            'unsupported',
            `Cannot save a native pivot at ${pivot.at}. ${pivot.nativeProblem}. Choose a clean copy to keep its values and the other formulas, or a numbers-only copy to keep values only`,
          )
      }
    }
  const { bytes, kind, notCurrent, notes } = writeWorkbook(book, { copy, now, cut, title, tidy })
  return {
    bytes,
    ...(notes === undefined ? {} : { notes }),
    ...(fileKinds.get(kind ?? '') ?? ordinaryFile),
    notCurrent: listed(notCurrent),
  }
}
export function leaveAsCsv(
  book: WorkbookReader,
  sheet: SheetId,
  format: 'csv' | 'tsv' = 'csv',
  settings?: DelimitedOutput,
): Left | Refusal<'too_large' | 'invalid'> {
  if (
    !['csv', 'tsv'].includes(format) ||
    (settings !== undefined && Result.isFailure(readAs(delimitedOutput, settings)))
  )
    return refuse('invalid', 'Choose CSV or TSV with a supported encoding and number locale')
  const encoding = settings?.encoding ?? 'utf-8'
  const pictures = [...(book.sheet(sheet)?.filledRows.values() ?? [])].some((cells) =>
    [...cells.values()].some((cell) => pictureIn(cell) !== undefined),
  )
  const own = book.sheet(sheet),
    notes = [...(own === undefined ? [] : pivotsLeftAsValues(book, [own])), ...(pictures ? [picturesLeftOut] : [])]
  try {
    return {
      ...(notes.length === 0 ? {} : { notes }),
      bytes: delimitedBytes(`\uFEFF${writeCsv(book, sheet, format === 'tsv' ? '\t' : ',', settings)}`, encoding),
      type: (format === 'tsv' ? 'text/tab-separated-values' : 'text/csv') + '; charset=' + encoding,
      ending: format,
      notCurrent: listed(whatLeaves(book, 'numbers').notCurrent, sheet),
    }
  } catch (problem) {
    if (problem instanceof TooFarApart) return refuse('too_large', problem.message)
    throw problem
  }
}
