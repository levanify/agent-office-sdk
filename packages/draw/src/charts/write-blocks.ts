import { attribute, child, element, withAttributes, type Element } from '@office/ooxml'
import { blockLabels } from './block-labels.ts'
import { changedChild, rebuilt, renamed, sizeWord, withOurs } from './block-shell.ts'
import { labelsOfGroups, looksOfGroups } from './block-marks.ts'
import { numbersOf } from './block-numbers.ts'
import { withRoom } from './label-room.ts'
import type { ChartSpec, Legend, Plot, Title, Value } from './chart-spec.ts'
import { declared } from './extensions.ts'
import { memoryElement } from './memory.ts'
import { layoutOf } from './table-layout.ts'
import { cellsIn } from './table-place.ts'

type Blocks = Extract<Plot, { readonly kind: 'blocks' }>
const lies = (from: string | undefined): 'row' | undefined => {
  const cells = cellsIn(from)
  return cells !== undefined && cells.row === cells.lastRow && cells.lastColumn > cells.column ? 'row' : undefined
}
const level = (values: readonly Value[], count: number, more: Element['attributes'] = {}): Element =>
  element(
    'cx:lvl',
    { ptCount: count, ...more },
    values.flatMap((v, idx) => (v === null || v === '' ? [] : [element('cx:pt', { idx }, [String(v)])])),
  )
function dataElement(shell: Element, plot: Blocks, labels: string | undefined, values: string | undefined): Element {
  const { rows, series, drawn } = plot,
    count = rows.keys.length,
    [line] = series,
    direction = (dim: string): string | undefined =>
      cellsIn(values) === undefined ? attribute(child(child(shell, dim), 'cx:f'), 'dir') : lies(values),
    cells = (dim: string, from: string | undefined): readonly Element[] =>
      from === undefined ? [] : [element('cx:f', { dir: direction(dim) }, [from])]
  return rebuilt(
    shell,
    ['cx:strDim', 'cx:numDim'],
    [
      rows.labels.kind === 'none'
        ? undefined
        : element('cx:strDim', { type: 'cat' }, [
            ...cells('cx:strDim', labels),
            ...(line.waiting === undefined ? rows.labels.levels.map((l) => level(l, count)) : []),
          ]),
      element('cx:numDim', { type: sizeWord(drawn) }, [
        ...cells('cx:numDim', values),
        level(
          line.values.values.map((v) => (typeof v === 'number' ? v : null)),
          count,
          { formatCode: line.values.format ?? 'General' },
        ),
      ]),
    ],
  )
}
const textData = (from: string | undefined, text: string): Element =>
  element('cx:tx', {}, [
    element('cx:txData', {}, [
      ...(from === undefined ? [] : [element('cx:f', {}, [from])]),
      element('cx:v', {}, [text]),
    ]),
  ])
function seriesElement(shell: Element, { drawn, rows, series }: Blocks, name: string | undefined): Element {
  const [line] = series,
    numbers = numbersOf({ drawn, rows }),
    at = new Map(rows.keys.map((key, i) => [key, numbers.ofRow[i] ?? i])),
    points = line.waiting === undefined ? line.points : []
  const looks = [
    ...points.flatMap((p) => {
      const idx = at.get(p.key),
        look = p.parts.find((e) => e.name === 'c:spPr')
      return idx === undefined
        ? []
        : [{ idx, e: element('cx:dataPt', { idx }, look === undefined ? [] : [renamed(look, 'cx:spPr')]) }]
    }),
    ...looksOfGroups(line, numbers).map(({ index, mark }) => ({ idx: index, e: withAttributes(mark, { idx: index }) })),
  ]
    .sort((a, b) => a.idx - b.idx)
    .map(({ e }) => e)
  const labels = blockLabels(
    line.labels,
    line.waiting === undefined ? at : new Map(),
    labelsOfGroups(line, numbers),
    child(shell, 'cx:dataLabels'),
  )
  return withAttributes(
    rebuilt(
      shell,
      ['cx:dataLabels'],
      [
        line.name === undefined ? undefined : textData(name ?? line.name.from, line.name.text),
        renamed(line.look, 'cx:spPr'),
        ...looks,
        labels === undefined ? undefined : withRoom(labels, drawn),
      ],
    ),
    line.number === 0 ? {} : { formatIdx: line.number },
  )
}
function titleElement(shell: Element | undefined, title: Title): Element {
  const own = shell ?? element('cx:title', { pos: 't' }),
    align = attribute(own, 'align')
  return withAttributes(
    rebuilt(
      own,
      [],
      [
        title.from !== undefined || (title.rich === undefined && title.text !== '')
          ? textData(title.from, title.text)
          : title.rich === undefined
            ? undefined
            : element('cx:tx', {}, [renamed(title.rich, 'cx:rich')]),
        renamed(title.look, 'cx:spPr'),
        renamed(title.words, 'cx:txPr'),
      ],
    ),
    {
      align: title.layout !== undefined ? 'min' : align === undefined || align === 'min' ? 'ctr' : align,
      overlay: title.overlay,
    },
  )
}
const sides: Readonly<Record<Legend['side'], string>> = { right: 'r', left: 'l', top: 't', bottom: 'b', corner: 'r' }
const legendElement = (shell: Element | undefined, legend: Legend): Element => {
  const own = shell ?? element('cx:legend'),
    pos = sides[legend.side],
    before = attribute(own, 'pos') === pos ? attribute(own, 'align') : undefined,
    align = pos === 'r' && before === 'min' ? undefined : before
  return withAttributes(rebuilt(own, [], [renamed(legend.look, 'cx:spPr'), renamed(legend.words, 'cx:txPr')]), {
    pos,
    align: legend.side === 'corner' ? 'min' : (align ?? 'ctr'),
    overlay: legend.overlay,
  })
}
function outsideData(spec: ChartSpec): Element | undefined {
  const pointer = spec.keptOutside.find((e) => e.name === 'c:externalData')
  return pointer === undefined
    ? undefined
    : element('cx:externalData', {
        ...pointer.attributes,
        'cx:autoUpdate': attribute(child(pointer, 'c:autoUpdate'), 'val') ?? '0',
      })
}
export function writeBlocks(spec: ChartSpec, plot: Blocks): Element {
  const layout = spec.source.kind === 'table' ? layoutOf(spec, spec.source) : undefined,
    [line] = plot.series,
    refs = layout?.series.get(line.number),
    region = (e: Element): Element => {
      const surface = child(e, 'cx:plotSurface') ?? element('cx:plotSurface')
      return changedChild(
        rebuilt(
          e,
          ['cx:plotSurface'],
          [
            spec.plotLook === undefined && child(e, 'cx:plotSurface') === undefined
              ? undefined
              : rebuilt(surface, [], [renamed(spec.plotLook, 'cx:spPr')]),
          ],
        ),
        'cx:series',
        (s) => seriesElement(s, plot, refs?.name),
      )
    }
  const held = changedChild(plot.shell, 'cx:chartData', (e) =>
    rebuilt(
      changedChild(e, 'cx:data', (d) =>
        dataElement(d, plot, layout?.labels ?? plot.rows.labels.from, refs?.values ?? line.values.from),
      ),
      [],
      [outsideData(spec)],
    ),
  )
  const drawn = changedChild(held, 'cx:chart', (chart) =>
    rebuilt(
      changedChild(chart, 'cx:plotArea', (area) => changedChild(area, 'cx:plotAreaRegion', region)),
      ['cx:title', 'cx:legend'],
      [
        spec.title === undefined ? undefined : titleElement(child(chart, 'cx:title'), spec.title),
        spec.legend === undefined ? undefined : legendElement(child(chart, 'cx:legend'), spec.legend),
      ],
    ),
  )
  const whole = rebuilt(drawn, [], [renamed(spec.look, 'cx:spPr'), renamed(spec.words, 'cx:txPr')])
  return declared(withOurs(whole, memoryElement(spec)), spec.prefixes)
}
