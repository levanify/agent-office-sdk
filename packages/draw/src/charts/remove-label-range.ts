import { child, childrenOf, element, elementsOf, withChildren, type Element } from '@office/ooxml'
import { isOn, value } from './assembled.ts'
import { contentWords, uris } from './chart-rules.data.ts'
import type { Labels, PointLabel } from './chart-spec.ts'
import { extensionIn, putExtension, withPieces } from './extensions.ts'

const fromCells = (e: Element) => e.name === 'a:fld' && e.attributes['type'] === 'CELLRANGE'

function styleOf(rich: Element, field: Element) {
  const p = child(rich, 'a:p')
  const props = child(p, 'a:pPr')
  const run = child(field, 'a:rPr')
  const style =
    run === undefined
      ? props
      : element('a:pPr', props?.attributes ?? {}, [
          ...(props === undefined ? [] : elementsOf(props)).filter((e) => e.name !== 'a:defRPr'),
          { ...run, name: 'a:defRPr' },
        ])
  return element(
    'c:txPr',
    {},
    [child(rich, 'a:bodyPr'), child(rich, 'a:lstStyle'), element('a:p', {}, style === undefined ? [] : [style])].filter(
      (e) => e !== undefined,
    ),
  )
}

export function withoutLabelRange(point: PointLabel, shows: Labels['shows']): PointLabel {
  if (point.gone === true || point.tint !== undefined) return point
  const { key, parts } = point
  const ext = extensionIn(parts, uris.labels)
  const tx = parts.find((e) => e.name === 'c:tx')
  const rich = child(tx, 'c:rich')
  const runs = childrenOf(rich, 'a:p').flatMap((p) => elementsOf(p))
  const field = runs.find(fromCells)
  if (field === undefined && point.inheritText !== true && isOn(ext, 'c15:showDataLabelsRange') !== true) return point
  const cleaned = putExtension(parts, uris.labels, withPieces(ext, uris.labels, [], ['c15:showDataLabelsRange']))
  if (tx !== undefined && field === undefined) return { key, parts: cleaned }
  if (
    field !== undefined &&
    rich !== undefined &&
    runs.some((e) => e.name === 'a:r' || (e.name === 'a:fld' && !fromCells(e)))
  ) {
    const retained = withChildren(
      rich,
      elementsOf(rich).map((e) =>
        e.name === 'a:p'
          ? withChildren(
              e,
              elementsOf(e).filter((r) => !fromCells(r)),
            )
          : e,
      ),
    )
    return { key, parts: cleaned.map((e) => (e === tx ? element('c:tx', {}, [retained]) : e)) }
  }
  const rest = cleaned.filter((e) => e.name !== 'c:tx' && ![...contentWords.values()].some((name) => name === e.name))
  if (rich !== undefined && field !== undefined && !rest.some((e) => e.name === 'c:txPr'))
    rest.push(styleOf(rich, field))
  return { key, parts: [...rest, ...[...contentWords].map(([kind, name]) => value(name, shows.includes(kind)))] }
}
