import { child, element, withAttributes, type Element } from '@office/ooxml'
import { z } from 'zod'
import { readBorders } from './lines.ts'
import { LineInput, lineElement } from './style-input.ts'
import type { Theme } from './theme.ts'
import { drop, put } from './tree.ts'

export const frameEdges = ['top', 'left', 'bottom', 'right'] as const
const [none, stroke] = LineInput.options
const PageLine = stroke.extend({
  dash: z.enum(['solid', 'double', 'dotted', 'dashed', 'triple', 'dashSmallGap', 'dotDash', 'dotDotDash']).optional(),
})
export const PageBorder = z.strictObject({
  edge: z.enum([...frameEdges, 'all']),
  line: z.union([none, PageLine]),
  display: z.enum(['allPages', 'firstPage', 'notFirstPage']).optional(),
  zOrder: z.enum(['front', 'back']).optional(),
  space: z.int().min(0).max(31).optional().describe('Points from the reference edge'),
  offsetFrom: z.enum(['text', 'page']).optional().describe('Applies to the entire frame'),
})
export function withPageBorder(properties: Element, change: z.infer<typeof PageBorder>, theme: Theme): Element {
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
