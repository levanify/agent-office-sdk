import type { SeriesInk } from './chart-facts.ts'

export const dashes = [{ value: 'solid', says: 'Solid' }, { value: 'dashed', says: 'Dashes' }, { value: 'dotted', says: 'Dots' }, { value: 'dashDot', says: 'Dash and dot' }, { value: 'longDash', says: 'Long dashes' }] as const
export interface ChartInk { readonly name: string; readonly colour: string }
export function chartInkFor(theme: readonly ChartInk[], colour: string): SeriesInk {
  const found = theme.find((t) => t.colour.toUpperCase() === colour.toUpperCase())
  return found === undefined ? colour.toUpperCase() : { theme: found.name }
}
export const shownInk = (theme: readonly ChartInk[], ink: SeriesInk | undefined): string | undefined => (ink === undefined ? undefined : typeof ink === 'string' ? ink.toLowerCase() : theme.find((t) => t.name === ink.theme)?.colour)
