import { each, type NonEmpty } from '@office/core'
import { newShell } from './block-shell.ts'
import type { BlockKind, ChartSpec, Labels, Line, Plot, Rows } from './chart-spec.ts'
import { plainLabels } from './defaults.ts'
import { words } from './looks.ts'

export const usualBlockLabels = (kind: BlockKind, size: number): Labels =>
  plainLabels(kind === 'treemap' ? 'inside_end' : 'centre', {
    shows: [kind === 'funnel' ? 'value' : 'category'],
    words: words({ size, ...(kind === 'funnel' ? {} : { colour: { theme: 'light1' } }) }),
  })
const labelled = (labels: Labels | undefined, kind: BlockKind, size: number): Labels => {
  if (labels === undefined || labels.gone || (labels.shows.length === 0 && labels.cells === undefined))
    return usualBlockLabels(kind, size)
  return kind === 'funnel' || labels.shows.includes('category')
    ? { ...labels, kept: [] }
    : { ...labels, shows: ['category', ...labels.shows], kept: [] }
}
export const newBlocks = (kind: BlockKind, rows: Rows, series: NonEmpty<Line>): Plot => ({
  kind: 'blocks',
  drawn: kind,
  rows,
  series,
  shell: newShell(kind),
  kept: [],
})
export function asBlocks(spec: ChartSpec, kind: BlockKind, rows: Rows, lines: NonEmpty<Line>, size: number): ChartSpec {
  const series = each(lines, (l): Line => ({
    ...l,
    ownLabels: undefined,
    besideLabels: undefined,
    labels: labelled(l.labels, kind, size),
    kept: [],
  }))
  return {
    plot: newBlocks(kind, rows, series),
    title: spec.title,
    titleGone: spec.titleGone,
    legend: spec.legend === undefined ? undefined : { ...spec.legend, leftOut: [], layout: undefined, kept: [] },
    look: spec.look,
    words: spec.words,
    plotLook: spec.plotLook,
    blanks: 'gap',
    onlyVisible: true,
    from1904: spec.from1904,
    source: spec.source,
    straights: [],
    nextSeries: spec.nextSeries,
    nextRow: spec.nextRow,
    keptOutside: spec.keptOutside.filter((e) => e.name === 'c:externalData'),
    keptInside: [],
    keptInPlot: [],
    prefixes: spec.prefixes,
  }
}
