import { linesOf } from './chart.ts'
import { errorTexts } from './chart-rules.data.ts'
import type { ChartSpec, Data, Labels, Source, Value } from './chart-spec.ts'

export interface Column { readonly id: string; readonly words: boolean; readonly heading: string | null; readonly values: readonly Value[]; readonly format?: string | undefined; readonly formats?: Data['formats'] }
export interface SeriesRefs { readonly name: string; readonly values: string; readonly x?: string; readonly size?: string; readonly texts?: string }
export interface TableLayout { readonly columns: readonly Column[]; readonly labels: string | undefined; readonly series: ReadonlyMap<number, SeriesRefs> }

export type TableSource = Extract<Source, { readonly kind: 'table' }>
interface Later { readonly number: number; readonly labels: Labels; readonly count: number }

export function letters(column: number): string {
  let text = '', n = column
  while (n > 0) { text = String.fromCharCode(65 + ((n - 1) % 26)) + text; n = Math.floor((n - 1) / 26) }
  return text
}
export const holdsWords = (values: readonly Value[]): boolean => values.some((v) => typeof v === 'string' && !errorTexts.has(v))
const plainSheet = /^[A-Za-z_][A-Za-z0-9_.]*$/, cellLike = /^([A-Za-z]{1,3}\d+|[Rr]\d*[Cc]\d*)$/
export const sheetInFormula = (name: string): string => (plainSheet.test(name) && !cellLike.test(name) ? name : `'${name.replaceAll("'", "''")}'`)
const range = (sheet: string, column: number, fromRow: number, count: number, toColumn = column): string =>
  `${sheetInFormula(sheet)}!$${letters(column)}$${fromRow}${count <= 1 && toColumn === column ? '' : `:$${letters(toColumn)}$${fromRow + Math.max(count, 1) - 1}`}`

export function layoutOf(spec: ChartSpec, at: TableSource): TableLayout {
  const columns: Column[] = [], series = new Map<number, SeriesRefs>(), first = at.row + 1
  const add = (column: Column): number => { columns.push(column); return at.column + columns.length - 1 }
  const heading = (column: number): string => range(at.sheet, column, at.row, 1), body = (column: number, count: number): string => range(at.sheet, column, first, count)
  const texts: Later[] = []
  const later = (number: number, labels: Labels | undefined, count: number): void => { if (labels?.cells !== undefined) texts.push({ number, labels, count }) }
  let labels: string | undefined
  if (spec.plot.kind === 'dots') {
    for (const s of spec.plot.series) {
      const count = s.keys.length, x = add({ id: `x ${s.number}`, words: holdsWords(s.x.values), heading: s.name === undefined ? 'X' : `${s.name.text} X`, values: s.x.values, format: s.x.format, formats: s.x.formats }), y = add({ id: `y ${s.number}`, words: false, heading: s.name?.text ?? null, values: s.y.values, format: s.y.format, formats: s.y.formats })
      const size = s.size === undefined ? undefined : add({ id: `size ${s.number}`, words: false, heading: s.name === undefined ? 'Size' : `${s.name.text} size`, values: s.size.values, format: s.size.format, formats: s.size.formats })
      series.set(s.number, { name: heading(y), values: body(y, count), x: body(x, count), ...(size === undefined ? {} : { size: body(size, count) }) })
      later(s.number, s.labels, count)
    }
  } else {
    const { rows } = spec.plot, count = rows.keys.length, levels = rows.labels.levels.length === 0 ? [[]] : rows.labels.levels.toReversed()
    for (const [i, level] of levels.entries()) add({ id: `labels ${levels.length - i}`, words: rows.labels.kind !== 'numbers', heading: null, values: level, ...(rows.labels.kind === 'numbers' ? { format: rows.labels.format, formats: rows.labels.formats } : {}) })
    labels = rows.labels.kind === 'none' ? undefined : range(at.sheet, at.column, first, count, at.column + levels.length - 1)
    for (const s of linesOf(spec)) {
      const column = add({ id: `values ${s.number}`, words: false, heading: s.name?.text ?? null, values: s.values.values, format: s.values.format, formats: s.values.formats })
      series.set(s.number, { name: heading(column), values: body(column, count) })
      later(s.number, s.labels, count)
    }
  }
  for (const { number, labels: own, count } of texts) {
    const refs = series.get(number), column = add({ id: `texts ${number}`, words: true, heading: null, values: own.cells?.texts ?? [] })
    if (refs !== undefined) series.set(number, { ...refs, texts: body(column, count) })
  }
  return { columns, labels, series }
}
