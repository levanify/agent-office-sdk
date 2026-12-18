import { ChartShelf, shelfContext, storedChart, type WritesCharts } from '@office/draw'
import { emptyDeck, shapesOn, writeDeck } from '@office/deck'
import { OfficePackage, textOfBytes } from '@office/ooxml'
import type { Context } from '@office/core'
import type { CellsOf } from './chart-chains.ts'

export interface ChartHost {
  readonly file: WritesCharts
  readonly on: string
  readonly embedded: boolean
  readonly context: Context
  readonly cells: CellsOf | undefined
  readonly latest: () => string
  readonly snapshot: () => string
}
function shelf(kind: 'deck' | 'sheet'): ChartHost {
  const file = new ChartShelf(kind)
  let column = 1
  return {
    file, on: 'page', embedded: kind === 'deck', context: shelfContext(), latest: () => file.names.at(-1) ?? '',
    cells: kind === 'deck' ? undefined : (values) => { const name = columnName(column); column++; values.forEach((v, i) => { file.cells.set(`Data!${name}${i + 1}`, v) }); return `Data!${name}1:${name}${values.length}` },
    snapshot: () => file.names.map((name) => { const files = file.charts.files(name); return files === undefined ? '' : JSON.stringify(storedChart(files)) }).join('\n'),
  }
}
const columnName = (n: number): string => (n <= 26 ? String.fromCharCode(64 + n) : columnName(Math.floor((n - 1) / 26)) + columnName(((n - 1) % 26) + 1))
function deck(): ChartHost {
  const file = emptyDeck('Charts'), slide = file.slides[0]
  if (slide === undefined) throw new Error('An empty deck has a slide')
  return {
    file, on: 'Slide 1', embedded: true, context: shelfContext(), cells: undefined,
    latest: () => `${slide.id}/${shapesOn(file.tree(slide.path)).filter((s) => s.kind === 'chart').at(-1)?.id ?? ''}`,
    snapshot: () => { const saved = OfficePackage.open(writeDeck(file).bytes); return saved.paths.map((path) => `${path}\n${textOfBytes(saved.bytes(path) ?? new Uint8Array())}`).join('\n') },
  }
}
export const hosts = { shelf: (): ChartHost => shelf('deck'), cells: (): ChartHost => shelf('sheet'), deck } as const
