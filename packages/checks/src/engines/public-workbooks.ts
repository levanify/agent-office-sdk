import { readdir, readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { OfficePackage } from '@office/ooxml'
import type { Scalar } from '@office/sheet'
import { startCalculating } from '../../../sheet/src/calculator/calculate.ts'
import { writeFormula } from '../../../sheet/src/calculator/formula-text.ts'
import { tokensOf } from '../../../sheet/src/calculator/formula-tree.ts'
import { readWorkbook } from '../../../sheet/src/file/read-workbook.ts'

export const sources = { 'Apache POI': 'apache-poi/test-data', 'Open XML SDK': 'open-xml-sdk/test', BetterOffice: 'betteroffice', Univer: 'univer', 'Univer workspace': 'univer-workspace' } as const
export type Source = keyof typeof sources
export interface Compared { readonly place: string; readonly functions: readonly string[]; readonly formula: string; readonly excel: string; readonly ours: string; readonly is: 'same' | 'different' | 'not worked out' }
export interface PublicWorkbook { readonly name: string; readonly cells: readonly Compared[] }

export async function workbooksIn(folder: string): Promise<readonly string[]> {
  const all = await readdir(folder, { recursive: true }).catch(() => [])
  return all.filter((path) => /\.xls[xm]$/i.test(path) && !/(?:^|\/)(?:node_modules|\.git|~\$)/.test(path)).toSorted().map((path) => join(folder, path))
}
function savedByExcel(bytes: Uint8Array): boolean {
  try { return /<(?:\w+:)?Application>Microsoft (?:Macintosh )?Excel</.test(OfficePackage.open(bytes).text('docProps/app.xml') ?? '') } catch { return false }
}
const plain = (value: Scalar): string | number | boolean | null => (typeof value === 'object' && value !== null ? value.error : value)
const near = (a: Scalar, b: Scalar): boolean => {
  const [x, y] = [plain(a), plain(b)]
  return x === y || (x === null && (y === 0 || y === '')) || (typeof x === 'number' && typeof y === 'number' && Math.abs(x - y) <= 1e-12 * Math.max(Math.abs(x), Math.abs(y)))
}
const calledIn = (formula: Parameters<typeof tokensOf>[0]): readonly string[] => [...new Set(tokensOf(formula).flatMap((t) => (t.kind === 'word' && t.called ? [t.text.toUpperCase().replace(/^_XLFN\.(?:_XLWS\.)?/, '')] : [])))]
export async function comparedWithExcel(path: string): Promise<PublicWorkbook | undefined> {
  const bytes = new Uint8Array(await readFile(path))
  if (!savedByExcel(bytes)) return undefined
  const { book } = readWorkbook(bytes, { title: path, zone: 'UTC' }), saved = new Map(book.sheets.flatMap((sheet) => [...sheet.filledRows].flatMap(([row, cells]) => [...cells].flatMap(([column, cell]) => (cell.result === undefined ? [] : [[`${sheet.id}/${row}/${column}`, cell.result] as const])))))
  const { workings: { cells } } = startCalculating(book)
  return { name: path, cells: [...cells.all].flatMap((node): readonly Compared[] => {
    const formula = cells.cellOf(node)?.formula, excel = saved.get(node.name), sheet = book.sheets[node.at.sheet]
    if (!node.calculates || formula === undefined || sheet === undefined || excel === undefined || excel.state === 'missing') return []
    const worked = node.state === 'calculated'
    return [{ place: `${sheet.name} ${node.at.row}/${node.at.column}`, functions: calledIn(formula), formula: writeFormula(formula, { book, sheet, row: node.at.row, column: node.at.column }), excel: String(plain(excel.value)), ours: worked ? String(plain(node.value)) : node.state, is: !worked ? 'not worked out' : near(node.value, excel.value) ? 'same' : 'different' }]
  }) }
}
