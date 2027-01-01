import { statSync } from 'node:fs'
import { readdir, readFile } from 'node:fs/promises'
import { basename, join } from 'node:path'
import { NotAnOfficeFile, OfficePackage } from '@office/ooxml'
import { readWorkbook, type Workbook } from '@office/sheet'
import { startCalculating } from '../../../sheet/src/calculator/start-calculating.ts'
import { functionNames } from '../../../sheet/src/calculator/function-list.ts'
import { writeFormula } from '../../../sheet/src/calculator/formula-text.ts'
import { tokensOf } from '../../../sheet/src/calculator/formula-tree.ts'
import { errorCodes, type Scalar } from '../../../sheet/src/model/cell.ts'
import { oldWorkbook } from './old-workbook.ts'

export const sources = {
  'Apache POI': 'apache-poi/test-data',
  'Open XML SDK': 'open-xml-sdk/test',
  BetterOffice: 'betteroffice',
  Univer: 'univer',
  'Univer workspace': 'univer-workspace',
} as const
export type Source = keyof typeof sources
export interface Compared {
  readonly place: string
  readonly functions: readonly string[]
  readonly formula: string
  readonly excel: string
  readonly ours: string
  readonly is: 'same' | 'different' | 'not worked out'
}
export interface Explained {
  readonly file: string
  readonly formula: RegExp
  readonly why: string
}
export interface NotOpened {
  readonly why: string
}
export interface PublicWorkbook {
  readonly name: string
  readonly cells: readonly Compared[]
}

export async function workbooksIn(folder: string): Promise<readonly string[]> {
  const all =
    statSync(folder, { throwIfNoEntry: false })?.isDirectory() === true
      ? await readdir(folder, { recursive: true })
      : []
  return all
    .filter((path) => /\.xls[xm]$/i.test(path) && !/(?:^|\/)(?:node_modules|\.git|~\$)/.test(path))
    .toSorted()
    .map((path) => join(folder, path))
}
function savedByExcel(bytes: Uint8Array): boolean {
  try {
    return /<(?:\w+:)?Application>Microsoft (?:Macintosh )?Excel</.test(
      OfficePackage.open(bytes).text('docProps/app.xml') ?? '',
    )
  } catch (error) {
    if (error instanceof NotAnOfficeFile) return false
    throw error
  }
}
const plain = (value: Scalar): string | number | boolean | null =>
  typeof value === 'object' && value !== null ? value.error : value
const near = (a: Scalar, b: Scalar): boolean => {
  const [x, y] = [plain(a), plain(b)]
  return (
    x === y ||
    (x === null && (y === 0 || y === '')) ||
    (typeof x === 'number' && typeof y === 'number' && Math.abs(x - y) <= 1e-12 * Math.max(Math.abs(x), Math.abs(y)))
  )
}
const calledIn = (formula: Parameters<typeof tokensOf>[0]): readonly string[] => [
  ...new Set(
    tokensOf(formula).flatMap((t) =>
      t.kind === 'word' && t.called ? [t.text.toUpperCase().replace(/^_XLFN\.(?:_XLWS\.)?/, '')] : [],
    ),
  ),
]
const report = (error: unknown): string => (error instanceof Error ? error.message : String(error))
const openedBook = (bytes: Uint8Array, title: string): Workbook | string => {
  try {
    return readWorkbook(bytes, { title, zone: 'UTC' }).book
  } catch (error) {
    return report(error)
  }
}
export async function comparedWithExcel(path: string): Promise<PublicWorkbook | NotOpened | 'not by Excel'> {
  const bytes = new Uint8Array(await readFile(path))
  if (!savedByExcel(bytes)) return 'not by Excel'
  const book = openedBook(bytes, path)
  if (typeof book === 'string') return { why: book }
  return {
    name: path,
    cells: comparedCells(
      book,
      new Map(
        book.sheets.flatMap((sheet) =>
          [...sheet.filledRows].flatMap(([row, cells]) =>
            [...cells].flatMap(([column, { result }]) =>
              result?.state === 'saved' ? [[`${sheet.id}/${row}/${column}`, result.value] as const] : [],
            ),
          ),
        ),
      ),
    ),
  }
}
export function comparedCells(book: Workbook, saved: ReadonlyMap<string, Scalar>): readonly Compared[] {
  const {
    workings: { cells },
  } = startCalculating(book)
  return [...cells.all].flatMap((node): readonly Compared[] => {
    const formula = cells.cellOf(node)?.formula,
      excel = saved.get(node.name),
      sheet = book.sheets[node.at.sheet]
    if (!node.calculates || formula === undefined || sheet === undefined || excel === undefined) return []
    const worked = node.state === 'calculated'
    return [
      {
        place: `${sheet.name} ${node.at.row}/${node.at.column}`,
        functions: calledIn(formula),
        formula: writeFormula(formula, { book, sheet, row: node.at.row, column: node.at.column }),
        excel: String(plain(excel)),
        ours: worked ? String(plain(node.value)) : node.state,
        is: !worked ? 'not worked out' : near(node.value, excel) ? 'same' : 'different',
      },
    ]
  })
}
const scalarOf = (value: string | number | boolean): Scalar => {
  const code = errorCodes.find((c) => c === value)
  return code === undefined ? value : { error: code }
}
export async function comparedWithOldExcel(
  old: string,
  converted: string,
): Promise<PublicWorkbook | NotOpened | 'not by Excel'> {
  const its = oldWorkbook(new Uint8Array(await readFile(old)))
  if (its === undefined || its.savedBy === '') return 'not by Excel'
  const book = openedBook(new Uint8Array(await readFile(converted)), old)
  if (typeof book === 'string') return { why: book }
  if (book.sheets.some((sheet, i) => sheet.name !== its.sheets[i]?.name)) return { why: 'Its sheets have other names' }
  return {
    name: old,
    cells: comparedCells(
      book,
      new Map(
        book.sheets.flatMap((sheet, i) =>
          [...(its.sheets[i]?.results ?? [])].map(([at, value]) => [`${sheet.id}/${at}`, scalarOf(value)] as const),
        ),
      ),
    ),
  }
}

const ours = new Set(functionNames()),
  moves = new Set(['NOW', 'TODAY', 'RAND', 'RANDBETWEEN'])
const cannotKnow = ({ functions, formula }: Compared): boolean =>
  functions.some((f) => !ours.has(f) || moves.has(f)) || formula.includes('[')
export function unexplained({ name, cells }: PublicWorkbook, reasons: readonly Explained[]): readonly string[] {
  const file = basename(name),
    known = reasons.filter((r) => r.file === file)
  return cells
    .filter(
      (c) =>
        (c.is === 'different' || (c.is === 'not worked out' && !cannotKnow(c))) &&
        !known.some((r) => r.formula.test(c.formula)),
    )
    .map(
      (c) =>
        `${file} ${c.place} ${c.formula.slice(0, 120)}: Excel ${c.excel.slice(0, 40)}, ours ${c.ours.slice(0, 40)}`,
    )
}
