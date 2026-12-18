import type { Shown } from '@office/draw'
import { shownValue, type Cell, type Scalar } from '../model/cell.ts'
import type { CellLook, CellLooks } from './cell-looks.ts'

export interface CellContent {
  readonly kind: 'empty' | 'text' | 'number' | 'boolean' | 'error'
  readonly shown: Shown
}
export interface ContentView { readonly zeros: boolean }
const asText = (text: string): Shown => ({ text, colour: undefined, fill: undefined, skips: [], impossible: false, general: false })
const nothing = (): CellContent => ({ kind: 'empty', shown: asText('') })

export function contentOf(value: Scalar, looks: CellLooks, format: string, width: number | undefined, { zeros }: ContentView): CellContent {
  if (value === null || value === '') return nothing()
  if (typeof value === 'object') return { kind: 'error', shown: asText(value.error) }
  if (typeof value === 'number' && value === 0 && !zeros) return nothing()
  const shown = looks.formats.show(value, format, width)
  return { kind: typeof value === 'string' ? 'text' : typeof value === 'number' ? 'number' : 'boolean', shown }
}
export const contentOfCell = (cell: Cell, looks: CellLooks, look: CellLook, width: number | undefined, view: ContentView): CellContent => contentOf(shownValue(cell), looks, look.style.numberFormat, width, view)
export const isBlank = (cell: Cell | undefined): boolean => cell === undefined || (cell.formula === undefined && cell.spilledFrom === undefined && (cell.typed === null || cell.typed === ''))
export const onScreen = (text: string, looks: CellLooks, look: CellLook): number => {
  const em = look.size * 96 / 72
  let pixels = 0
  for (const character of text) pixels += Math.round(looks.fonts.width(character, look.font) * em)
  return pixels * 0.75
}
