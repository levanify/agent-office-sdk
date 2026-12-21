import { child, type Element } from '@office/ooxml'
import { colourIn, type Theme } from './theme.ts'
import { lengthOf, wholeOf } from './tree.ts'

export interface Line { readonly kind: string; readonly width: number; readonly colour: string; readonly space: number }
export interface Edges<T> { readonly top: T; readonly left: T; readonly bottom: T; readonly right: T }
export type Borders = Partial<Edges<Line | undefined>> & { readonly between?: Line | undefined; readonly insideH?: Line | undefined; readonly insideV?: Line | undefined }

export function readLine(theme: Theme, e: Element | undefined, keepSpace = false): Line | undefined {
  const kind = e?.attributes['w:val']
  if (e === undefined || kind === undefined) return undefined
  if ((kind === 'nil' || kind === 'none') && (!keepSpace || e.attributes['w:space'] === undefined)) return undefined
  return { kind, width: Math.max(0.25, (wholeOf(e.attributes['w:sz']) ?? 4) / 8), colour: colourIn(theme, e, 'border') ?? '#000000', space: wholeOf(e.attributes['w:space']) ?? 0 }
}
export function readBorders(theme: Theme, e: Element | undefined): Borders {
  if (e === undefined) return {}
  const named = [['top', 'w:top'], ['left', 'w:left'], ['left', 'w:start'], ['bottom', 'w:bottom'], ['right', 'w:right'], ['right', 'w:end'], ['between', 'w:between'], ['insideH', 'w:insideH'], ['insideV', 'w:insideV']] as const
  const found = named.flatMap(([name, tag]) => { const line = child(e, tag); return line === undefined ? [] : [[name, readLine(theme, line, e.name === 'w:pBdr' && (name === 'left' || name === 'right'))] as const] })
  return Object.fromEntries(found)
}
export function readEdges(e: Element | undefined): Partial<Edges<number>> {
  const width = (...names: readonly string[]): number | undefined => {
    for (const name of names) { const side = child(e, name); if (side !== undefined) return side.attributes['w:type'] === 'nil' ? 0 : lengthOf(side.attributes['w:w']) }
    return undefined
  }
  const top = width('w:top'), left = width('w:left', 'w:start'), bottom = width('w:bottom'), right = width('w:right', 'w:end')
  return { ...(top === undefined ? {} : { top }), ...(left === undefined ? {} : { left }), ...(bottom === undefined ? {} : { bottom }), ...(right === undefined ? {} : { right }) }
}
