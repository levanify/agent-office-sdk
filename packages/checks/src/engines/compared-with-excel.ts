import { formatNumber } from '@office/draw'
import { startCalculating } from '../../../sheet/src/calculator/start-calculating.ts'
import { tokensOf } from '../../../sheet/src/calculator/formula-tree.ts'
import type { Result, Scalar } from '../../../sheet/src/model/cell.ts'
import type { Workbook } from '@office/sheet'
import { hashOf, type ModelFile } from './model-files.ts'

export interface ModelDifference {
  readonly cell: string
  readonly ours: string
}
export interface DifferentCell extends ModelDifference {
  readonly kind: string
  readonly functions: readonly string[]
}
export interface ComparedModel {
  readonly filled: number
  readonly counts: Readonly<Record<string, number>>
  readonly different: readonly DifferentCell[]
}
const errorIn = (value: Scalar): string | undefined =>
  typeof value === 'object' && value !== null ? value.error : undefined
const asText = (value: number, format: string, date1904: boolean): string =>
  formatNumber(value, format, { date1904 }).text
export function judged(
  ours: Scalar,
  excel: Scalar,
  format: string,
  date1904: boolean,
): 'identical' | 'same to 14 digits' | `different: ${string}` {
  const ourError = errorIn(ours),
    itsError = errorIn(excel)
  if (ours === excel || (ourError !== undefined && ourError === itsError)) return 'identical'
  if (typeof ours !== 'number' || typeof excel !== 'number')
    return ourError !== undefined
      ? `different: we say ${ourError}`
      : itsError !== undefined
        ? `different: Excel says ${itsError}`
        : 'different: another kind of value'
  if (excel === 0 || ours === 0) return 'different: zero on one side'
  if (ours.toPrecision(14) === excel.toPrecision(14) || Math.abs(ours - excel) <= 5e-15 * Math.abs(excel))
    return asText(ours, format, date1904) === asText(excel, format, date1904)
      ? 'same to 14 digits'
      : 'different: another text in the cell'
  return Math.abs(ours - excel) < 1e-10 * Math.abs(excel) ? 'different: after 10 digits' : 'different: another number'
}
const placeOfFile = /^(.*)(\[[^\]]+\])([^\]]+)$/
function isTitleWithoutFolder(ours: Scalar, excel: Scalar): boolean {
  if (typeof ours !== 'string' || typeof excel !== 'string') return false
  const [, folder, title, sheet] = placeOfFile.exec(ours) ?? [],
    [, , saved, itsSheet] = placeOfFile.exec(excel) ?? []
  return folder === '' && title !== undefined && saved !== undefined && sheet === itsSheet
}
const hashOfResult = (model: string, cell: string, value: Scalar): string =>
  hashOf(
    `${model} ${cell} ${errorIn(value) ?? (typeof value === 'number' ? value.toPrecision(14) : `${typeof value} ${JSON.stringify(value)}`)}`,
  )
export function comparedWithSaved({ hash }: Pick<ModelFile, 'hash'>, book: Workbook): ComparedModel {
  const before = new Map<string, Result>(),
    counts: Record<string, number> = {},
    different: DifferentCell[] = [],
    add = (kind: string): void => {
      counts[kind] = (counts[kind] ?? 0) + 1
    }
  for (const sheet of book.sheets)
    for (const [row, cells] of sheet.filledRows)
      for (const [column, cell] of cells)
        if (cell.result !== undefined) before.set(`${sheet.id}/${row}/${column}`, cell.result)
  const {
    workings: { cells },
  } = startCalculating(book)
  for (const node of cells.all) {
    if (!node.calculates) continue
    const saved = before.get(node.name),
      cell = cells.cellOf(node),
      place = `${node.at.sheet + 1}!R${node.at.row}C${node.at.column}`
    if (saved?.state !== 'saved') {
      add('no saved result')
      continue
    }
    if (node.state !== 'calculated') {
      add('only Excel can tell')
      continue
    }
    const kind = judged(node.value, saved.value, book.style(cell?.style ?? 0).numberFormat, book.calculation.date1904)
    if (kind === 'identical' || kind === 'same to 14 digits') {
      add(kind)
      continue
    }
    const functions =
      cell?.formula === undefined
        ? ['(spilled)']
        : [...new Set(tokensOf(cell.formula).flatMap((t) => (t.kind === 'word' && t.called ? [t.text] : [])))]
    if (functions.includes('CELL') && isTitleWithoutFolder(node.value, saved.value)) {
      add('the title, without the folder')
      continue
    }
    add('different')
    different.push({ cell: place, ours: hashOfResult(hash, place, node.value), kind, functions })
  }
  return { filled: cells.all.length, counts, different }
}
export function notAsKnown(
  different: readonly ModelDifference[],
  known: readonly ModelDifference[],
): readonly string[] {
  const now = new Map(different.map((d) => [d.cell, d.ours])),
    listed = new Map(known.map((d) => [d.cell, d.ours]))
  return [
    ...[...now]
      .filter(([cell]) => !listed.has(cell))
      .map(([cell]) => `${cell} differs from Excel, and is not in the list`),
    ...[...listed].flatMap(([cell, ours]) => {
      const is = now.get(cell)
      return is === undefined
        ? [`${cell} is in the list, and no longer differs. Take it out`]
        : is === ours
          ? []
          : [`${cell} differs from Excel in another way than the list says`]
    }),
  ]
}
