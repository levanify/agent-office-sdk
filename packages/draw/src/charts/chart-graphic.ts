import { attribute, child, element, withAttributes, withChildren, type Element } from '@office/ooxml'
import { changedChild } from './block-shell.ts'

export interface ChartPartKind {
  readonly relation: string
  readonly content: string
  readonly graphic: string
  readonly needs: { readonly prefix: string; readonly uri: string } | undefined
}
const usual: Readonly<ChartPartKind> = {
  relation: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart',
  content: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
  graphic: 'http://schemas.openxmlformats.org/drawingml/2006/chart',
  needs: undefined,
}
const newer: Readonly<ChartPartKind> = {
  relation: 'http://schemas.microsoft.com/office/2014/relationships/chartEx',
  content: 'application/vnd.ms-office.chartex+xml',
  graphic: 'http://schemas.microsoft.com/office/drawing/2014/chartex',
  needs: { prefix: 'cx1', uri: 'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex' },
}
const funnel: Readonly<ChartPartKind> = {
  ...newer,
  needs: { prefix: 'cx2', uri: 'http://schemas.microsoft.com/office/drawing/2015/10/21/chartex' },
}
const isNewer = (chart: Element): boolean => chart.name === 'cx:chartSpace'
export function chartPartKind(chart: Element): ChartPartKind {
  if (!isNewer(chart)) return usual
  const region = child(child(child(chart, 'cx:chart'), 'cx:plotArea'), 'cx:plotAreaRegion')
  return attribute(child(region, 'cx:series'), 'layoutId') === 'funnel' ? funnel : newer
}
export const chartGraphicNames: ReadonlySet<string> = new Set(['c:chart', 'cx:chart'])
export function chartGraphic(chart: Element, reference: string): Element {
  const { graphic } = chartPartKind(chart),
    prefix = isNewer(chart) ? 'cx' : 'c'
  return element('a:graphicData', { uri: graphic }, [
    element(`${prefix}:chart`, { [`xmlns:${prefix}`]: graphic, 'r:id': reference }),
  ])
}
export const insteadOfChart = 'This chart needs Office 2016 or newer.'
export function chartChoice(
  chart: Element,
  frame: Element,
  instead: Element,
  attributes: Element['attributes'] = {},
): Element {
  const { needs } = chartPartKind(chart)
  return needs === undefined
    ? withAttributes(frame, attributes)
    : element(
        'mc:AlternateContent',
        { ...attributes, 'xmlns:mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006' },
        [
          element('mc:Choice', { [`xmlns:${needs.prefix}`]: needs.uri, Requires: needs.prefix }, [frame]),
          element('mc:Fallback', {}, [instead]),
        ],
      )
}

const pointerNames = ['c:externalData', 'cx:externalData'] as const
export const workbookPointerOf = (chart: Element | undefined): string | undefined =>
  attribute(child(chart, pointerNames[0]) ?? child(child(chart, 'cx:chartData'), pointerNames[1]), 'r:id')
export function withWorkbookPointer(chart: Element, id: string): Element {
  const pointed = (parent: Element, name: string): Element =>
    changedChild(parent, name, (e) => withAttributes(e, { 'r:id': id }))
  return isNewer(chart)
    ? changedChild(chart, 'cx:chartData', (data) => pointed(data, pointerNames[1]))
    : pointed(chart, pointerNames[0])
}
export const withoutWorkbookPointer = (chart: Element): Element => {
  const bare = (parent: Element): Element =>
    withChildren(
      parent,
      parent.children.filter((c) => typeof c === 'string' || !pointerNames.some((name) => name === c.name)),
    )
  return isNewer(chart) ? changedChild(chart, 'cx:chartData', bare) : bare(chart)
}
