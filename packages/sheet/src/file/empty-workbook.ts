import { bytesOfText, element, OfficePackage, writeXml, type Element } from '@office/ooxml'
import type { Page } from '../model/sheet-parts.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { plainStyle, type CellStyle } from '../model/style.ts'
import { contentTypes, relationKinds } from './part-kinds.data.ts'
import { readWorkbook } from './read-workbook.ts'
import { blankTheme } from './blank-theme.ts'
import { firstStyles } from './write-styles.ts'

const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
export function chartPage(page: Page, drawing: string): string {
  return writeXml(
    element('chartsheet', { xmlns: main, 'xmlns:r': office }, [
      element('sheetViews', {}, [element('sheetView', { workbookViewId: 0 })]),
      element('pageMargins', page.margins),
      element('pageSetup', { paperSize: page.paper, orientation: page.landscape ? 'landscape' : 'portrait' }),
      element('drawing', { 'r:id': drawing }),
    ]),
  )
}
const blankSheet = (): Element =>
  element('worksheet', { xmlns: main, 'xmlns:r': office }, [
    element('dimension', { ref: 'A1' }),
    element('sheetViews', {}, [element('sheetView', { tabSelected: true, workbookViewId: 0 })]),
    element('sheetFormatPr', { defaultRowHeight: 15 }),
    element('sheetData'),
    element('pageMargins', { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 }),
    element('pageSetup', { paperSize: 9, orientation: 'portrait' }),
  ])
const defaults = [
  ['rels', contentTypes.relations],
  ['xml', 'application/xml'],
] as const
export function blankPackage(normal: CellStyle, theme?: string): OfficePackage {
  const types = element(
    'Types',
    { xmlns: 'http://schemas.openxmlformats.org/package/2006/content-types' },
    defaults.map(([Extension, ContentType]) => element('Default', { Extension, ContentType })),
  )
  const pkg = new OfficePackage(new Map([['[Content_Types].xml', bytesOfText(writeXml(types))]]))
  const book = element('workbook', { xmlns: main, 'xmlns:r': office }, [
    element('workbookPr'),
    element('bookViews', {}, [
      element('workbookView', { xWindow: 0, yWindow: 0, windowWidth: 28800, windowHeight: 15000 }),
    ]),
    element('sheets', {}, [element('sheet', { name: 'Sheet1', sheetId: 1, 'r:id': 'rId1' })]),
    element('calcPr', { calcId: 191029 }),
  ])
  pkg.relate('', relationKinds.workbook, 'xl/workbook.xml')
  pkg.setXml('xl/workbook.xml', book, contentTypes.workbook)
  pkg.relate('xl/workbook.xml', relationKinds.worksheet, 'xl/worksheets/sheet1.xml')
  pkg.relate('xl/workbook.xml', relationKinds.theme, 'xl/theme/theme1.xml')
  pkg.relate('xl/workbook.xml', relationKinds.styles, 'xl/styles.xml')
  pkg.setXml('xl/worksheets/sheet1.xml', blankSheet(), contentTypes.worksheet)
  pkg.setBytes('xl/theme/theme1.xml', bytesOfText(theme ?? blankTheme()), contentTypes.theme)
  pkg.setBytes('xl/styles.xml', bytesOfText(firstStyles(normal)), contentTypes.styles)
  return pkg
}
export const emptyWorkbookFile = (): Uint8Array => blankPackage(plainStyle()).save()
export const emptyWorkbook = (title: string, normal: CellStyle = plainStyle(), theme?: string): Workbook =>
  readWorkbook(blankPackage(normal, theme).save(), { title, zone: 'UTC' }).book
