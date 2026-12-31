import { child, element, withAttributes, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import { taking } from '@office/core'
import { readBorders } from './lines.ts'
import { LineInput, lineElement } from './style-input.ts'
import type { Theme } from './theme.ts'
import { drop, put } from './tree.ts'

export const frameEdges = ['top', 'left', 'bottom', 'right'] as const
const [none, stroke] = LineInput.members
const PageLine = taking({
  ...stroke.fields,
  dash: Schema.optional(
    Schema.Literals(['solid', 'double', 'dotted', 'dashed', 'triple', 'dashSmallGap', 'dotDash', 'dotDotDash']),
  ),
})
export const PageBorder = taking({
  edge: Schema.Literals([...frameEdges, 'all']),
  line: Schema.Union([none, PageLine]),
  display: Schema.optional(Schema.Literals(['allPages', 'firstPage', 'notFirstPage'])),
  zOrder: Schema.optional(Schema.Literals(['front', 'back'])),
  space: Schema.optional(
    Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(31)).annotate({
      description: 'Points from the reference edge',
    }),
  ),
  offsetFrom: Schema.optional(
    Schema.Literals(['text', 'page']).annotate({ description: 'Applies to the entire frame' }),
  ),
})
export function withPageBorder(properties: Element, change: typeof PageBorder.Type, theme: Theme): Element {
  let frame = child(properties, 'w:pgBorders') ?? element('w:pgBorders')
  if (change.offsetFrom !== undefined) frame = withAttributes(frame, { 'w:offsetFrom': change.offsetFrom })
  if (change.display !== undefined) frame = withAttributes(frame, { 'w:display': change.display })
  if (change.zOrder !== undefined) frame = withAttributes(frame, { 'w:zOrder': change.zOrder })
  for (const edge of frameEdges) {
    if (change.edge !== 'all' && edge !== change.edge) continue
    const name = 'w:' + edge
    if (change.line === 'none') frame = drop(frame, name)
    else {
      const { dash, ...line } = change.line
      const border = lineElement(name, line, theme, change.space)
      frame = put(frame, dash === undefined || dash === 'solid' ? border : withAttributes(border, { 'w:val': dash }))
    }
  }
  return frame.children.length === 0 ? drop(properties, 'w:pgBorders') : put(properties, frame)
}
export function frameOf(properties: Element, theme: Theme) {
  const frame = child(properties, 'w:pgBorders')
  return {
    edges: readBorders(theme, frame),
    display: frame?.attributes['w:display'] ?? 'allPages',
    zOrder: frame?.attributes['w:zOrder'] ?? 'front',
    offsetFrom: frame?.attributes['w:offsetFrom'] === 'page' ? 'page' : 'text',
  }
}
