import {
  attribute,
  child,
  childrenOf,
  element,
  elementsOf,
  withAttributes,
  withChildren,
  type Element,
} from '@office/ooxml'
import { assembled, others, pulled } from './assembled.ts'
import type { BlockKind } from './chart-spec.ts'
import { uris } from './chart-rules.data.ts'

export const renamed = <E extends Element | undefined>(e: E, name: string): E | Element =>
  e === undefined ? e : { ...e, name }
export const changedChild = (parent: Element, name: string, change: (e: Element) => Element): Element =>
  withChildren(
    parent,
    parent.children.map((c) => (typeof c !== 'string' && c.name === name ? change(c) : c)),
  )
export const rebuilt = (
  parent: Element,
  taken: readonly string[],
  next: readonly (Element | undefined)[],
): Element => ({
  ...assembled(parent.name, parent.name, [...others(parent, ...taken), ...next]),
  attributes: parent.attributes,
})
export const sizeWord = (kind: BlockKind): 'val' | 'size' => (kind === 'funnel' ? 'val' : 'size')

export function newShell(kind: BlockKind): Element {
  const layout =
      kind === 'treemap' ? [element('cx:layoutPr', {}, [element('cx:parentLabelLayout', { val: 'overlapping' })])] : [],
    series = element('cx:series', { layoutId: kind, uniqueId: '{00000000-0000-4000-8000-000000000001}' }, [
      element('cx:dataId', { val: 0 }),
      ...layout,
    ]),
    axis = element('cx:axis', { id: 1 }, [element('cx:catScaling', { gapWidth: 0.06 }), element('cx:tickLabels')])
  return element('cx:chartSpace', {}, [
    element('cx:chartData', {}, [element('cx:data', { id: 0 })]),
    element('cx:chart', {}, [
      element('cx:plotArea', {}, [element('cx:plotAreaRegion', {}, [series]), ...(kind === 'funnel' ? [axis] : [])]),
    ]),
  ])
}

const isOurs = (ext: Element): boolean => attribute(ext, 'uri')?.toLowerCase() === uris.ours.toLowerCase()
export const ourExtension = (space: Element): Element | undefined =>
  childrenOf(child(space, 'cx:extLst'), 'cx:ext').find(isOurs)
export function withOurs(space: Element, ours: Element | undefined): Element {
  const all = [
    ...childrenOf(child(space, 'cx:extLst'), 'cx:ext').filter((ext) => !isOurs(ext)),
    ...(ours === undefined ? [] : [renamed(ours, 'cx:ext')]),
  ]
  return rebuilt(space, ['cx:extLst'], [all.length === 0 ? undefined : element('cx:extLst', {}, all)])
}
export const withoutNote = (tree: Element): Element =>
  tree.name === 'cx:chartSpace' && ourExtension(tree) !== undefined ? withOurs(tree, undefined) : tree
const bareDim = (dim: Element): readonly Element[] => {
  const cells = child(dim, 'cx:f')
  return cells === undefined || attribute(cells, 'dir') === undefined
    ? []
    : [withChildren(dim, [withChildren(cells, [])])]
}
export function shellOf(space: Element): Element {
  const data = (e: Element): Element =>
      withChildren(
        e,
        elementsOf(e).flatMap((c) => (/^cx:(str|num)Dim$/.test(c.name) ? bareDim(c) : [c])),
      ),
    labels = (e: Element): Element => withAttributes(withChildren(e, childrenOf(e, 'cx:extLst')), { pos: undefined }),
    series = (e: Element): Element => {
      const own = changedChild(pulled(e, 'cx:tx', 'cx:spPr', 'cx:dataPt'), 'cx:dataLabels', labels)
      return withAttributes(child(own, 'cx:dataLabels')?.children.length === 0 ? pulled(own, 'cx:dataLabels') : own, {
        formatIdx: undefined,
      })
    },
    region = (e: Element): Element =>
      changedChild(
        changedChild(e, 'cx:plotSurface', (s) => pulled(s, 'cx:spPr')),
        'cx:series',
        series,
      ),
    chart = (e: Element): Element =>
      changedChild(
        changedChild(
          changedChild(e, 'cx:title', (t) => pulled(t, 'cx:tx', 'cx:spPr', 'cx:txPr')),
          'cx:legend',
          (l) => pulled(l, 'cx:spPr', 'cx:txPr'),
        ),
        'cx:plotArea',
        (area) => changedChild(area, 'cx:plotAreaRegion', region),
      )
  return changedChild(
    changedChild(withOurs(pulled(space, 'cx:spPr', 'cx:txPr'), undefined), 'cx:chartData', (held) =>
      changedChild(pulled(held, 'cx:externalData'), 'cx:data', data),
    ),
    'cx:chart',
    chart,
  )
}
export const carriesMore = (shell: Element): boolean =>
  elementsOf(shell).some((e) =>
    ['cx:extLst', 'cx:fmtOvrs', 'cx:clrMapOvr', 'cx:valueColors'].includes(e.name) ? true : carriesMore(e),
  )
