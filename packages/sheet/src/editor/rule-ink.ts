import type { CSSProperties } from 'react'
import { colourOf, themeNames, type ColourInput } from '../changing/style-input.ts'
import type { FormatRule } from '../model/sheet-parts.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import type { RuleLook } from './format-draft.ts'
import type { SheetView } from './sheet-view.ts'

export function inkSaid(book: WorkbookReader, colour: string): ColourInput {
  const at = book.theme.colours.findIndex((c) => c.toLowerCase() === colour.toLowerCase()), name = themeNames[at]
  return name === undefined ? colour.toUpperCase() : { theme: name }
}
export const inkShown = (view: SheetView, ink: ColourInput | undefined): string | undefined => (ink === undefined ? undefined : view.measured().metrics.looks.colour(colourOf(ink)))
export function lookStyle(view: SheetView, look: RuleLook): CSSProperties {
  const colour = inkShown(view, look.colour), fill = inkShown(view, look.fill), line = typeof look.border === 'object' && look.border !== null && look.border.kind !== 'none' ? inkShown(view, look.border.colour) ?? '#000000' : undefined, lines = [...(look.underline === 'single' || look.underline === 'double' ? ['underline'] : []), ...(look.strike === true ? ['line-through'] : [])]
  return { ...(colour === undefined ? {} : { color: colour }), ...(fill === undefined ? {} : { background: fill }), ...(line === undefined ? {} : { boxShadow: `inset 0 0 0 1px ${line}` }), ...(look.bold === true ? { fontWeight: 700 } : {}), ...(look.italic === true ? { fontStyle: 'italic' } : {}), ...(lines.length === 0 ? {} : { textDecoration: lines.join(' ') }) }
}
export function scaleStyle(view: SheetView, { kind, stops }: FormatRule): CSSProperties | undefined {
  const colours = stops.flatMap((s) => (s.colour === undefined ? [] : [view.measured().metrics.looks.colour(s.colour) ?? '#FFFFFF'])), [first] = colours
  if (first === undefined) return undefined
  return kind === 'colorScale' ? { background: `linear-gradient(to right, ${colours.join(', ')})` } : kind === 'dataBar' ? { background: `linear-gradient(to right, ${first} 62%, transparent 62%)` } : undefined
}
