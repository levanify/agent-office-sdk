import { isRefusal, refuse } from '@office/core'
import type { FontBook } from '@office/draw'
import {
  arrive, changedPlaces, changeFor, copyOf, differencesOf, guardedParts, leaveAsCsv, leaveAsOffice, linksIn, markOf, officeEndings, pagesAt, placeAt, readSheet, searchEntries, sheet, sheetAt, shownAt, signedBy, snapshotFor, valueAt, type Workbook, type WorkbookReader,
} from '@office/sheet'
import { serve, type Served } from '../artifacts/open-file.ts'
import { citedFiles } from './cited-files.ts'

export const spreadsheets = (fonts: FontBook): Served => serve<WorkbookReader, Workbook>({
  name: 'spreadsheet', core: sheet, common: ['setCells', 'insertRows', 'setStyle', 'fillCells', 'linkTo', 'addChart'], endings: officeEndings,
  readOffice: arrive,
  writeOffice: (book, { copy, format, place, cut }) => {
    if (format === 'office') return place === undefined ? leaveAsOffice(book, copy, new Date().toISOString(), cut) : refuse('invalid', 'An Office file always holds the whole workbook. Leave out "place", or ask for csv, pdf or png')
    const on = sheetAt(book, place)
    return isRefusal(on) ? on : leaveAsCsv(book, on)
  },
  read: readSheet, searchEntries, pages: (book, place) => pagesAt(book, place, fonts), placeOf: placeAt, shownAt, valueAt, markOf, links: linksIn, cites: citedFiles, changed: changedPlaces, differences: differencesOf, guarded: guardedParts, copy: copyOf, snapshotFor, signedBy, changeFor,
})
