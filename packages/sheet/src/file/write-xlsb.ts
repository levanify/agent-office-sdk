import { binaryStyles } from './xlsb-styles.ts'
import { writeBinaryNames } from './xlsb-names.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { pictureIn, shownValue, type Scalar } from '../model/cell.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { binarySelection, type Positioned } from './binary-selection.ts'
import type { Left } from './office-file.ts'
import { relationKinds } from './part-kinds.data.ts'
import { picturesLeftOut, type Copy } from './what-leaves.ts'
import { joinXls, long, numberBytes, words } from './xls-binary.ts'
import { errorByte, formulaBytes } from './xls-tokens.ts'
import { binaryBook, binaryRecord, binaryString, binaryView } from './xlsb-output.ts'
import { binaryType } from './xlsb-records.ts'

function rowHeader(cells: readonly Positioned[], first: Positioned, start: number) {
  const spans: Uint8Array[] = []
  let left = first.column - 1,
    right = left
  for (let i = start + 1; i < cells.length; i++) {
    const next = cells[i]
    if (next === undefined || next.row !== first.row) break
    const column = next.column - 1
    if (column >>> 10 !== left >>> 10) {
      spans.push(long(left), long(right))
      left = column
    }
    right = column
  }
  spans.push(long(left), long(right))
  return binaryRecord(
    0,
    long(first.row - 1),
    long(0),
    words(300, 0),
    Uint8Array.of(0),
    long(spans.length / 2),
    ...spans,
  )
}
function valueRecord(column: number, style: number, value: Scalar, tokens: Uint8Array | undefined) {
  const at = joinXls([long(column), long(style)])
  if (value === null) return binaryRecord(1, at)
  const [plain, formula, payload] =
    typeof value === 'string'
      ? ([6, 8, binaryString(value)] as const)
      : typeof value === 'number'
        ? ([5, 9, numberBytes(value)] as const)
        : typeof value === 'boolean'
          ? ([4, 10, Uint8Array.of(Number(value))] as const)
          : ([3, 11, Uint8Array.of(errorByte(value.error) ?? 0)] as const)
  return tokens === undefined
    ? binaryRecord(plain, at, payload)
    : binaryRecord(formula, at, payload, words(0), long(tokens.length), tokens, long(0))
}
export function leaveAsXlsb(book: WorkbookReader, copy: Copy, place?: string): Left | Refusal {
  const checked = binarySelection(book, copy, place, 'XLSB')
  if (isRefusal(checked)) return checked
  const { sheets, tabs, leaving } = checked
  const packageFile = new OfficePackage(new Map())
  const root = 'xl/workbook.bin'
  packageFile.relate('', relationKinds.workbook, root)
  const labels: Uint8Array[] = []
  const styles = new Map([[0, 0]])
  const notes = new Set([
    'XLSB conversion keeps values, number formats and supported formulas. Other formatting, objects and scripts are omitted.',
  ])
  const { entries, fields } = writeBinaryNames(copy === 'full' ? book.names : [], sheets, place === undefined, book)
  if (copy !== 'numbers' && entries.length < book.names.length)
    notes.add('Only supported visible workbook names available to the whole selection were converted.')
  let budget = 30000000
  for (const [index, sheet] of sheets.entries()) {
    const path = 'xl/worksheets/sheet' + (index + 1) + '.bin'
    const relation = packageFile.relate(root, relationKinds.worksheet, path)
    labels.push(binaryRecord(0x9c, long(0), long(index + 1), binaryString(relation), binaryString(sheet.name)))
    const cells = tabs[index] ?? []
    const data: Uint8Array[] = []
    let height = 0,
      width = 0
    for (const [i, position] of cells.entries()) {
      const { row, column, cell: source } = position
      if (row !== height) {
        const header = rowHeader(cells, position, i)
        budget -= header.length
        data.push(header)
        height = row
      }
      width = Math.max(width, column)
      const cell = leaving.cell(sheet.id, row, column, source)
      let value = shownValue(cell)
      if (pictureIn(cell) !== undefined) notes.add(picturesLeftOut)
      if (value === null && cell.formula !== undefined)
        return refuse('unconfirmed', 'Calculate formulas before exporting XLSB')
      let tokens =
        cell.formula === undefined
          ? undefined
          : formulaBytes(
              cell.formula,
              { book, sheet, row, column },
              sheets,
              (name) => fields.get(name.toLowerCase()),
              12,
            )
      if (value !== null && typeof value === 'object' && errorByte(value.error) === undefined) {
        value = value.error
        tokens = undefined
        notes.add('Modern errors were converted to their error text.')
      }
      if (copy !== 'numbers' && source.formula !== undefined && tokens === undefined)
        notes.add(
          'Unsupported formulas and links outside the selection were converted to cached values and will not update.',
        )
      const look = book.style(cell.style)
      const format = look.numberFormat
      if (format.length > 255) return refuse('too_large', 'An XLSB number format must fit in 255 characters')
      if (look.fill.pattern === 'gradient') notes.add('Gradient fills were converted to solid fills.')
      if (look.font.name.length > 31 || look.font.size < 1 || look.font.size > 409)
        return refuse('unsupported', 'XLSB cannot preserve this font name or size')
      const style = styles.get(cell.style) ?? styles.size
      styles.set(cell.style, style)
      const bytes = valueRecord(column - 1, style, value, tokens)
      budget -= bytes.length
      if (budget < 0) return refuse('too_large', 'XLSB cell records exceed the conversion limit')
      data.push(bytes)
    }
    const bytes = joinXls([
      binaryView(index === 0, Math.max(0, height - 1), Math.max(0, width - 1)),
      ...data,
      binaryRecord(0x92),
      binaryRecord(0x82),
    ])
    packageFile.setBytes(path, bytes, binaryType + 'worksheet')
  }
  packageFile.setBytes(
    root,
    binaryBook(labels, book.calculation, entries),
    binaryType + 'sheet.binary.macroEnabled.main',
  )
  packageFile.relate(root, relationKinds.styles, 'xl/styles.bin')
  packageFile.setBytes(
    'xl/styles.bin',
    binaryStyles([...styles.keys()].map((index) => book.style(index))),
    binaryType + 'styles',
  )
  return {
    bytes: packageFile.save(),
    ending: 'xlsb',
    type: binaryType + 'sheet.binary.macroEnabled.12',
    notes: [...notes],
    notCurrent: [],
  }
}
