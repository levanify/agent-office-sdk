import { child, childrenOf, element, withAttributes, withChildren, type Element } from '@office/ooxml'
import { assembled, value } from './assembled.ts'
import { contentWords, placeWords, uris } from './chart-rules.data.ts'
import { labelContents, type LabelTint, type Labels } from './chart-spec.ts'
import { extensionIn, putExtension, withPieces } from './extensions.ts'
import { richText, withWords } from './looks.ts'

const shownFlags = (labels: Labels): readonly Element[] =>
  [...contentWords].map(([content, name]) => value(name, labels.shows.includes(content)))
const numberFormat = (labels: Labels): Element | undefined =>
  labels.format === undefined
    ? undefined
    : element('c:numFmt', { formatCode: labels.format.code, sourceLinked: labels.format.linked })
const placeOf = (labels: Labels): Element | undefined =>
  labels.place === undefined ? undefined : value('c:dLblPos', placeWords.get(labels.place) ?? 'ctr')

export function labelFromText(labels: Labels, index: number): Element {
  const shows = labels.shows.length === 0 ? { ...labels, shows: ['value'] as const } : labels
  return assembled('c:dLbl', 'c:dLbl', [
    value('c:idx', index),
    element('c:tx', {}, [richText(labels.cells?.texts[index] ?? '', labels.words)]),
    numberFormat(labels),
    labels.look,
    placeOf(labels),
    ...shownFlags(shows),
    labels.separator === undefined ? undefined : element('c:separator', {}, [labels.separator]),
  ])
}
export function labelFromCell(labels: Labels, series: number, index: number): Element {
  const rich = richText('x', labels.words),
    id = `{${series.toString(16).padStart(8, '0')}-0000-4000-8000-${index.toString(16).padStart(12, '0')}}`
  const asField = withChildren(
    rich,
    rich.children.map((p) =>
      typeof p === 'string' || p.name !== 'a:p'
        ? p
        : withChildren(
            p,
            [
              child(p, 'a:pPr'),
              ...childrenOf(p, 'a:r').map((run) =>
                element('a:fld', { id, type: 'CELLRANGE' }, [child(run, 'a:rPr'), element('a:t', {}, ['[CELLRANGE]'])]),
              ),
            ].filter((c) => c !== undefined),
          ),
    ),
  )
  return assembled('c:dLbl', 'c:dLbl', [
    value('c:idx', index),
    element('c:tx', {}, [asField]),
    numberFormat(labels),
    labels.look,
    placeOf(labels),
    ...shownFlags(labels),
    labels.separator === undefined ? undefined : element('c:separator', {}, [labels.separator]),
    element('c:extLst', {}, [element('c:ext', { uri: uris.labels }, [value('c15:showDataLabelsRange', true)])]),
  ])
}
export function tintedLabel(labels: Labels, tint: LabelTint, series: number, index: number, linked: boolean): Element {
  const own = { ...labels, words: withWords(labels.words, { colour: { theme: tint } }) }
  if (typeof labels.cells?.texts[index] === 'string')
    return linked ? labelFromCell(own, series, index) : labelFromText(own, index)
  return assembled('c:dLbl', 'c:dLbl', [
    value('c:idx', index),
    numberFormat(own),
    own.look,
    own.words,
    placeOf(own),
    ...shownFlags(own),
    own.separator === undefined ? undefined : element('c:separator', {}, [own.separator]),
  ])
}
export function pointParts(
  labels: Labels,
  parts: readonly Element[],
  series: number,
  index: number,
  linked: boolean,
): readonly Element[] {
  if (typeof labels.cells?.texts[index] !== 'string') return parts
  const own = { ...labels, words: parts.find((e) => e.name === 'c:txPr') ?? labels.words }
  const label = linked ? labelFromCell(own, series, index) : labelFromText(own, index)
  return [...parts.filter((e) => e.name !== 'c:txPr'), ...childrenOf(label, 'c:tx'), ...childrenOf(label, 'c:extLst')]
}
export function labelElement(
  labels: Labels,
  series: number,
  indexOf: (key: number) => number,
  count: number,
  linked: boolean,
): Element {
  const own = labels.points
    .map((p) => ({ index: indexOf(p.key), p }))
    .filter((x) => x.index >= 0 && !(labels.gone && x.p.gone !== true && x.p.tint !== undefined))
  const written = own.map(({ index, p }) => ({
    index,
    e:
      p.gone === true
        ? element('c:dLbl', {}, [value('c:idx', index), value('c:delete', true), ...p.kept])
        : p.tint !== undefined
          ? tintedLabel(labels, p.tint, series, index, linked)
          : assembled('c:dLbl', 'c:dLbl', [
              value('c:idx', index),
              ...(p.inheritText ? pointParts(labels, p.parts, series, index, linked) : p.parts),
            ]),
  }))
  const taken = new Set(own.map((x) => x.index))
  const fromCells =
    labels.cells === undefined || labels.gone
      ? []
      : Array.from({ length: count }, (_, i) => i)
          .filter((i) => !taken.has(i) && typeof labels.cells?.texts[i] === 'string')
          .map((index) => ({ index, e: linked ? labelFromCell(labels, series, index) : labelFromText(labels, index) }))
  const points = [...written, ...fromCells].sort((a, b) => a.index - b.index).map((x) => x.e)
  if (labels.gone)
    return assembled('c:dLbls', 'c:dLbls', [
      ...points,
      value('c:delete', true),
      ...labels.kept.filter((k) => k.name === 'c:extLst'),
    ])
  const kept =
    labels.cells === undefined || !linked
      ? labels.kept
      : putExtension(
          labels.kept,
          uris.labels,
          withPieces(
            extensionIn(labels.kept, uris.labels),
            uris.labels,
            [value('c15:showDataLabelsRange', true)],
            ['c15:showDataLabelsRange'],
          ),
        )
  return assembled('c:dLbls', 'c:dLbls', [
    ...points,
    numberFormat(labels),
    labels.look,
    labels.words,
    placeOf(labels),
    ...shownFlags(labels),
    labels.separator === undefined ? undefined : element('c:separator', {}, [labels.separator]),
    ...kept,
  ])
}
export const noLabels = (): Element =>
  element(
    'c:dLbls',
    {},
    labelContents.map((content) => value(contentWords.get(content) ?? '', false)).sort((a, b) => rank(a) - rank(b)),
  )
const rank = (e: Element): number => [...contentWords.values()].indexOf(e.name)
const textCache = (texts: readonly (string | null)[]): readonly Element[] => [
  value('c:ptCount', texts.length),
  ...texts.flatMap((t, i) =>
    t === null ? [] : [withAttributes(element('c:pt', {}, [element('c:v', {}, [t])]), { idx: i })],
  ),
]
export const cellTexts = (texts: readonly (string | null)[], ref: string): Element =>
  element('c:ext', { uri: uris.labelRange }, [
    element('c15:datalabelsRange', {}, [
      element('c15:f', {}, [ref]),
      element('c15:dlblRangeCache', {}, textCache(texts)),
    ]),
  ])
export const ownTexts = (texts: readonly (string | null)[]): Element =>
  element('c:ext', { uri: uris.ours }, [element('ao:texts', {}, textCache(texts))])
