import { attribute, child, childrenOf, textOf, type Element } from '@office/ooxml'
import { blockKindOf } from './block-rules.ts'
import { numbersIn } from './block-numbers.ts'
import { sizeWord } from './block-shell.ts'
import { agree, type readWorkbook } from './embedded-workbook.ts'
import { cellsIn } from './table-place.ts'

type Cell = ReturnType<typeof readWorkbook>
const indexes = (list: readonly Element[]): readonly number[] => list.map((e) => Number(attribute(e, 'idx')))
function* levelFaults(level: Element, count: number, name: string): Generator<string> {
  const places = indexes(childrenOf(level, 'cx:pt'))
  if (Number(attribute(level, 'ptCount')) !== count) yield `${name} has another number of points`
  if (places.some((i) => !Number.isInteger(i) || i < 0 || i >= count)) yield `${name} has a point after its last one`
  if (places.some((i, n) => i <= (places[n - 1] ?? -1))) yield `${name} has its points in the wrong order`
}
function* cellFaults(dim: Element, count: number, cell: Cell): Generator<string> {
  const { name } = dim,
    from = child(dim, 'cx:f'),
    at = from === undefined ? undefined : cellsIn(textOf(from)),
    levels = childrenOf(dim, 'cx:lvl')
  if (at === undefined) {
    yield `${name} does not say where its data is`
    return
  }
  const lying = attribute(from, 'dir') === 'row',
    long = lying ? at.lastColumn - at.column + 1 : at.lastRow - at.row + 1,
    deep = lying ? at.lastRow - at.row + 1 : at.lastColumn - at.column + 1
  if (long !== count || deep !== levels.length)
    yield `${name} covers ${long} by ${deep} cells and has ${count} points in ${levels.length} levels`
  for (const [i, level] of levels.entries()) {
    const said = new Map(childrenOf(level, 'cx:pt').map((p) => [Number(attribute(p, 'idx')), textOf(p)])),
      beside = levels.length - 1 - i
    for (let n = 0; n < count; n++) {
      const own = lying
          ? cell(at.sheet, at.row + beside, at.column + n)
          : cell(at.sheet, at.row + n, at.column + beside),
        shown = said.get(n)
      if (
        own === null || own === ''
          ? shown !== undefined
          : typeof own === 'number'
            ? !agree(own, Number(shown))
            : own !== shown
      )
        yield `${name} does not agree with the workbook`
    }
  }
}
export function* blockFaults(space: Element, cell: Cell | undefined): Generator<string> {
  const held = child(space, 'cx:chartData'),
    data = childrenOf(held, 'cx:data'),
    series = childrenOf(child(child(child(space, 'cx:chart'), 'cx:plotArea'), 'cx:plotAreaRegion'), 'cx:series'),
    ids = data.map((d) => attribute(d, 'id'))
  if (series.length === 0) yield 'There is no series'
  if (new Set(ids).size !== ids.length) yield 'Two sets of data have the same number'
  for (const s of series) {
    const own = data.find((d) => attribute(d, 'id') === attribute(child(s, 'cx:dataId'), 'val')),
      kind = blockKindOf(attribute(s, 'layoutId')),
      sizes = childrenOf(own, 'cx:numDim'),
      count = Number(attribute(child(sizes[0], 'cx:lvl'), 'ptCount') ?? 0)
    if (sizes.length !== 1 || kind === undefined || attribute(sizes[0], 'type') !== sizeWord(kind)) {
      yield 'A series has no numbers'
      continue
    }
    for (const dim of [...sizes, ...childrenOf(own, 'cx:strDim')]) {
      for (const level of childrenOf(dim, 'cx:lvl')) yield* levelFaults(level, count, dim.name)
      if (cell !== undefined) yield* cellFaults(dim, count, cell)
    }
    const labels = child(s, 'cx:dataLabels'),
      blocks =
        numbersIn(
          s,
          own,
          Array.from({ length: count }, (_, i) => i),
        )?.count ?? Number.POSITIVE_INFINITY
    for (const styled of [
      indexes(childrenOf(s, 'cx:dataPt')),
      indexes([...childrenOf(labels, 'cx:dataLabel'), ...childrenOf(labels, 'cx:dataLabelHidden')]),
    ]) {
      if (new Set(styled).size !== styled.length) yield 'A point is styled twice'
      if (styled.some((i) => !(i >= 0 && i < blocks))) yield 'A style belongs to a point that is gone'
    }
  }
}
