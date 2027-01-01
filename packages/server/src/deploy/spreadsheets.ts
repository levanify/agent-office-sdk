import { inflateRawSync } from 'node:zlib'
import { sizesIn } from '@office/ooxml'
import { type DelimitedOutput, isRefusal, refuse } from '@office/core'
import type { FontBook } from '@office/draw'
import {
  workbooks,
  arrive,
  cameBack,
  cellsWritten,
  changedPlaces,
  changeFor,
  contentIn,
  copyOf,
  differencesOf,
  guardedParts,
  halvesOf,
  leaveAsCsv,
  leaveAsOds,
  leaveAsXls,
  leaveAsXlsb,
  leaveAsOffice,
  linksIn,
  marks,
  officeEndings,
  pagesAt,
  placeAt,
  readSheet,
  searchEntries,
  seenSheet,
  sheet,
  sheetAt,
  sheetWith,
  shownAt,
  signedBy,
  snapshotFor,
  tallyCells,
  trailOf,
  valueAt,
  wentIn,
  whatIsLeft,
  whyNotTyped,
  withoutNumbers,
  type RustModule,
  type Workbook,
  type WorkbookReader,
} from '@office/sheet'
import { wordsOf } from '../pictures/drawn-pictures.ts'
import { serve, type Served } from '../artifacts/open-file.ts'
import { weightOf } from '../artifacts/file-weight.ts'
import { citedFiles } from './cited-files.ts'
import { dateNow } from './memory.ts'

function textSheet(book: WorkbookReader, format: 'csv' | 'tsv', place: string | undefined, settings?: DelimitedOutput) {
  const on = sheetAt(book, place)
  return isRefusal(on) ? on : leaveAsCsv(book, on, format, settings)
}

function binaryWriter(write: typeof leaveAsXls, format: 'XLS' | 'XLSB'): typeof leaveAsXls {
  return (book, copy, place) => {
    if (place === undefined) return write(book, copy)
    const on = sheetAt(book, place)
    if (isRefusal(on)) return refuse('invalid', `Choose a worksheet name for an ${format} copy or leave out place`)
    const selected = book.sheet(on)
    return selected === undefined
      ? refuse('invalid', 'The selected worksheet is missing')
      : write(book, copy, selected.name)
  }
}
function weighs(snapshot: Uint8Array): number {
  const packed = sizesIn(snapshot)?.find(({ name }) => name === 'cells.bin')
  if (packed === undefined) return weightOf(snapshot)
  const { cells, numbers, texts, spilled, formulas, parts, different } = tallyCells(
    packed.isSqueezed ? inflateRawSync(packed.data) : packed.data,
  )
  return (
    weightOf(snapshot, { 'cells.bin': 0, 'texts.json': 4 }) +
    cells * 52 +
    numbers * 150 +
    texts * 370 +
    spilled * 650 +
    formulas * 750 +
    parts * 20 +
    different * 490
  )
}
export const spreadsheets = (fonts: FontBook, engine?: RustModule): Served<'spreadsheet'> =>
  serve<WorkbookReader, Workbook, 'spreadsheet'>({
    name: 'spreadsheet',
    core: engine === undefined ? sheet : sheetWith(engine),
    formulas: workbooks.formulas(),
    common: ['setCells', 'insertRows', 'setStyle', 'fillCells', 'linkTo', 'addChart'],
    endings: officeEndings,
    readOffice: arrive,
    delimited: { read: arrive, write: textSheet },
    writeOds: leaveAsOds,
    writeXls: binaryWriter(leaveAsXls, 'XLS'),
    writeXlsb: binaryWriter(leaveAsXlsb, 'XLSB'),
    writeOffice: (book, { copy, format, place, cut, title, tidy }) => {
      if (format === 'office')
        return place === undefined
          ? leaveAsOffice(book, copy, dateNow().toISOString(), cut, title, tidy)
          : refuse(
              'invalid',
              'An Office file always holds the whole workbook. Leave out "place", or ask for csv, tsv, pdf or png',
            )
      return textSheet(book, format, place)
    },
    read: (book, ask) => {
      const result = readSheet(book, { ...ask, includeNotes: true }, wordsOf)
      if (
        isRefusal(result) ||
        ask.what !== 'outline' ||
        ask.place !== undefined ||
        ask.after !== undefined ||
        (ask.role !== 'owner' && ask.role !== 'editor')
      )
        return result
      return {
        ...result,
        notes: [
          'Use session with spreadsheet.filterView to inspect, save or remove personal filters. Fetch object with place and filterView to read matching rows.',
        ],
      }
    },
    searchEntries,
    pages: (book, place, title, _slides, now) => pagesAt(book, place, fonts, title, now),
    seen: (book, place) => seenSheet(book, place, fonts, whyNotTyped(book)),
    placeOf: placeAt,
    shownAt,
    valueAt,
    contentIn,
    marks,
    links: linksIn,
    linksShown: linksIn,
    cites: citedFiles,
    withoutNumbers,
    changed: (book, recorded, ask) => changedPlaces(book, recorded, ask, wordsOf),
    differences: differencesOf,
    guarded: guardedParts,
    cameBack,
    cellsWritten,
    halvesOf,
    whatIsLeft,
    wentIn,
    trail: trailOf,
    copy: copyOf,
    snapshotFor,
    weighs,
    signedBy,
    changeFor,
  })
