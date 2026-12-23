import { attribute, child, childrenOf, element, elementsOf, textOf, type Element } from '@office/ooxml'
import { assembled, value } from './assembled.ts'
import { contentWords, placeWords } from './chart-rules.data.ts'
import { labelTints, type LabelContent, type Labels, type PointLabel } from './chart-spec.ts'
import { renamed } from './block-shell.ts'
import { tintedLabel } from './write-labels.ts'

const shownBy = [
  ['value', 'value'],
  ['category', 'categoryName'],
  ['series', 'seriesName'],
] as const
const yes = (text: string | undefined): boolean => text === '1' || text === 'true'
const textPiece = (name: string, text: string | undefined): Element | undefined =>
  text === undefined ? undefined : element(name, {}, [text])

interface Pieces {
  readonly place: string | undefined
  readonly format: Element | undefined
  readonly look: Element | undefined
  readonly words: Element | undefined
  readonly shows: readonly LabelContent[]
  readonly separator: string | undefined
}
const written = (pieces: Pieces): readonly (Element | undefined)[] => [
  renamed(pieces.format, 'cx:numFmt'),
  renamed(pieces.look, 'cx:spPr'),
  renamed(pieces.words, 'cx:txPr'),
  element(
    'cx:visibility',
    Object.fromEntries(
      shownBy.toReversed().map(([content, name]) => [name, pieces.shows.includes(content) ? '1' : '0']),
    ),
  ),
  textPiece('cx:separator', pieces.separator),
]
function piecesOfPoint(parts: readonly Element[]): Pieces {
  const part = (name: string): Element | undefined => parts.find((e) => e.name === name),
    separator = part('c:separator')
  return {
    place: attribute(part('c:dLblPos'), 'val'),
    format: part('c:numFmt'),
    look: part('c:spPr'),
    words: part('c:txPr'),
    shows: [...contentWords].filter(([, name]) => attribute(part(name), 'val') === '1').map(([content]) => content),
    separator: separator === undefined ? undefined : textOf(separator),
  }
}
export function blockLabels(
  labels: Labels | undefined,
  keys: readonly number[],
  shell: Element | undefined,
): Element | undefined {
  if (labels === undefined || labels.gone) return undefined
  const at = new Map(keys.map((key, i) => [key, i])),
    points = labels.points
      .flatMap((point) => {
        const index = at.get(point.key)
        return index === undefined ? [] : [{ index, point }]
      })
      .sort((a, b) => a.index - b.index),
    all: Pieces = {
      place: labels.place === undefined ? undefined : placeWords.get(labels.place),
      format:
        labels.format === undefined
          ? undefined
          : element('c:numFmt', { formatCode: labels.format.code, sourceLinked: labels.format.linked }),
      look: labels.look,
      words: labels.words,
      shows: labels.shows,
      separator: labels.separator,
    }
  const single = (index: number, parts: readonly Element[]): Element => {
    const pieces = piecesOfPoint(parts)
    return {
      ...assembled('cx:dataLabel', 'cx:dataLabel', written(pieces)),
      attributes: { idx: String(index), ...(pieces.place === undefined ? {} : { pos: pieces.place }) },
    }
  }
  return {
    ...assembled('cx:dataLabels', 'cx:dataLabels', [
      ...written(all),
      ...points.flatMap(({ index, point }) =>
        point.gone === true
          ? []
          : [
              single(
                index,
                point.tint === undefined ? point.parts : elementsOf(tintedLabel(labels, point.tint, 0, index, false)),
              ),
            ],
      ),
      ...points.flatMap(({ index, point }) =>
        point.gone === true ? [element('cx:dataLabelHidden', { idx: index })] : [],
      ),
      child(shell, 'cx:extLst'),
    ]),
    attributes: all.place === undefined ? {} : { pos: all.place },
  }
}

const readPieces = (e: Element, usual: readonly LabelContent[]): Pieces => {
  const seen = child(e, 'cx:visibility'),
    separator = child(e, 'cx:separator')
  return {
    place: attribute(e, 'pos'),
    format: renamed(child(e, 'cx:numFmt'), 'c:numFmt'),
    look: renamed(child(e, 'cx:spPr'), 'c:spPr'),
    words: renamed(child(e, 'cx:txPr'), 'c:txPr'),
    shows:
      seen === undefined ? usual : shownBy.filter(([, name]) => yes(attribute(seen, name))).map(([content]) => content),
    separator: separator === undefined ? undefined : textOf(separator),
  }
}
const asParts = (p: Pieces): readonly Element[] =>
  elementsOf(
    assembled('c:dLbl', 'c:dLbl', [
      p.format,
      p.look,
      p.words,
      p.place === undefined ? undefined : value('c:dLblPos', p.place),
      ...[...contentWords].map(([content, name]) => value(name, p.shows.includes(content))),
      textPiece('c:separator', p.separator),
    ]),
  )
export function readBlockLabels(
  e: Element | undefined,
  keys: readonly number[],
  usual: readonly LabelContent[],
): Labels | undefined {
  if (e === undefined) return undefined
  const own = readPieces(e, usual),
    labels: Labels = {
      gone: false,
      shows: own.shows,
      place: [...placeWords].find(([, word]) => word === own.place)?.[0],
      format:
        own.format === undefined
          ? undefined
          : { code: attribute(own.format, 'formatCode') ?? '', linked: yes(attribute(own.format, 'sourceLinked')) },
      look: own.look,
      words: own.words,
      separator: own.separator,
      points: [],
      kept: [],
    },
    keyOf = (label: Element): number | undefined => keys[Number(attribute(label, 'idx'))]
  const single = childrenOf(e, 'cx:dataLabel').flatMap((label): readonly PointLabel[] => {
      const key = keyOf(label),
        parts = asParts(readPieces(label, own.shows)),
        tint = labelTints.find(
          (t) => JSON.stringify(elementsOf(tintedLabel(labels, t, 0, 0, false)).slice(1)) === JSON.stringify(parts),
        )
      return key === undefined ? [] : [tint === undefined ? { key, parts } : { key, tint }]
    }),
    hidden = childrenOf(e, 'cx:dataLabelHidden').flatMap((label): readonly PointLabel[] => {
      const key = keyOf(label)
      return key === undefined ? [] : [{ key, gone: true, kept: [] }]
    })
  return { ...labels, points: [...single, ...hidden] }
}
