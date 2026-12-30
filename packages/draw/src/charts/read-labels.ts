import { attribute, child, childrenOf, elementsOf, flagAt, textOf, type Element } from '@office/ooxml'
import { isOn, others, valueOf } from './assembled.ts'
import { contentWords, placeWords, uris } from './chart-rules.data.ts'
import {
  labelContents,
  labelTints,
  type CellTexts,
  type LabelPlace,
  type Labels,
  type NumberLook,
  type PointLabel,
} from './chart-spec.ts'
import { extension, extensionIn, putExtension, withPieces } from './extensions.ts'
import { labelFromCell, labelFromText, tintedLabel } from './write-labels.ts'

export const readFormat = (parent: Element): NumberLook | undefined => {
  const format = child(parent, 'c:numFmt')
  return format === undefined
    ? undefined
    : { code: attribute(format, 'formatCode') ?? '', linked: flagAt(format, 'sourceLinked') ?? true }
}
export const readPlace = (parent: Element): LabelPlace | undefined => {
  const word = valueOf(parent, 'c:dLblPos')
  return [...placeWords].find(([, w]) => w === word)?.[0]
}
export function readCellTexts(seriesExt: Element | undefined): CellTexts | undefined {
  const range = child(extension(seriesExt, uris.labelRange), 'c15:datalabelsRange')
  const own = child(extension(seriesExt, uris.ours), 'ao:texts'),
    cache = child(range, 'c15:dlblRangeCache') ?? own
  if (range === undefined && own === undefined) return undefined
  const count = Number(valueOf(cache, 'c:ptCount') ?? 0),
    texts = Array.from(
      { length: Number.isInteger(count) && count >= 0 && count < 1_048_577 ? count : 0 },
      (): string | null => null,
    )
  for (const p of childrenOf(cache, 'c:pt')) {
    const index = Number(attribute(p, 'idx'))
    if (index >= 0 && index < texts.length) texts[index] = textOf(child(p, 'c:v'))
  }
  return { texts, ...(range === undefined ? {} : { from: textOf(child(range, 'c15:f')) }) }
}
const shown = ['c:delete', 'c:numFmt', 'c:spPr', 'c:txPr', 'c:dLblPos', 'c:separator', 'c:dLbl'] as const
export function readSeriesLabels(
  e: Element,
  series: number,
  keys: readonly number[],
  texts: CellTexts | undefined,
): Labels {
  const flagged =
    isOn(
      child(extension(child(e, 'c:extLst'), uris.labels), 'c15:showDataLabelsRange') === undefined
        ? undefined
        : extension(child(e, 'c:extLst'), uris.labels),
      'c15:showDataLabelsRange',
    ) === true
  const linked = texts?.from !== undefined,
    cells = flagged || !linked ? texts : undefined,
    rest = others(e, ...shown, ...contentWords.values())
  const ext = extensionIn(rest, uris.labels),
    separator = child(e, 'c:separator')
  const labels: Labels = {
    gone: isOn(e, 'c:delete') === true,
    shows: labelContents.filter((content) => isOn(e, contentWords.get(content) ?? '') === true),
    place: readPlace(e),
    format: readFormat(e),
    look: child(e, 'c:spPr'),
    words: child(e, 'c:txPr'),
    separator: separator === undefined ? undefined : textOf(separator),
    cells,
    points: [],
    kept:
      cells === undefined
        ? rest
        : putExtension(rest, uris.labels, withPieces(ext, uris.labels, [], ['c15:showDataLabelsRange'])),
  }
  const points = childrenOf(e, 'c:dLbl').flatMap((p): readonly PointLabel[] => {
    const index = Number(valueOf(p, 'c:idx')),
      key = keys[index]
    if (key === undefined) return []
    if (isOn(p, 'c:delete') === true) return [{ key, gone: true, kept: childrenOf(p, 'c:extLst') }]
    if (
      cells !== undefined &&
      JSON.stringify(p) === JSON.stringify(linked ? labelFromCell(labels, series, index) : labelFromText(labels, index))
    )
      return []
    const tint = labelTints.find(
      (t) => JSON.stringify(tintedLabel(labels, t, series, index, linked)) === JSON.stringify(p),
    )
    if (tint !== undefined) return [{ key, tint }]
    return [{ key, parts: elementsOf(p).filter((x) => x.name !== 'c:idx' && x.name !== 'c:delete') }]
  })
  return { ...labels, points }
}
