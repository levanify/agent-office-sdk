import { child, element, withAttributes, type Element } from '@office/ooxml'
import { z } from 'zod'
import { readBorders } from './lines.ts'
import { LineInput, lineElement } from './style-input.ts'
import type { Theme } from './theme.ts'
import { drop, put } from './tree.ts'

export const frameEdges = ['top', 'left', 'bottom', 'right'] as const
export const PageBorder = z.strictObject({
  edge: z.enum([...frameEdges, 'all']),
  line: LineInput,
  space: z.int().min(0).max(31).optional().describe('Points from the reference edge'),
  offsetFrom: z.enum(['text', 'page']).optional().describe('Applies to the entire frame'),
})
export function withPageBorder(properties: Element, change: z.infer<typeof PageBorder>, theme: Theme): Element {
  let frame = child(properties, 'w:pgBorders') ?? element('w:pgBorders')
  if (change.offsetFrom !== undefined) frame = withAttributes(frame, { 'w:offsetFrom': change.offsetFrom })
  for (const edge of frameEdges) {
    if (change.edge !== 'all' && edge !== change.edge) continue
    const name = 'w:' + edge
    frame = change.line === 'none' ? drop(frame, name) : put(frame, lineElement(name, change.line, theme, change.space))
  }
  return frame.children.length === 0 ? drop(properties, 'w:pgBorders') : put(properties, frame)
}
export function frameOf(properties: Element, theme: Theme) {
  const frame = child(properties, 'w:pgBorders')
  return {
    edges: readBorders(theme, frame),
    offsetFrom: frame?.attributes['w:offsetFrom'] === 'page' ? 'page' : 'text',
  }
}
