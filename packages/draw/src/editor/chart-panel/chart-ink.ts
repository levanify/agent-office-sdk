import type { SeriesInk } from './chart-facts.ts'

export interface ChartInk { readonly inChart: string; readonly colour: string }
const same = (a: string, b: string): boolean => a.toUpperCase() === b.toUpperCase()
export const chartInkFor = (theme: readonly ChartInk[], colour: string): { readonly theme: string } | { readonly fixed: string } => { const found = theme.find((t) => same(t.colour, colour)); return found === undefined ? { fixed: colour.slice(1).toUpperCase() } : { theme: found.inChart } }
const otherNames: Readonly<Record<string, string>> = { dk1: 'tx1', lt1: 'bg1', dk2: 'tx2', lt2: 'bg2' }
export function shownInk(theme: readonly ChartInk[], ink: SeriesInk | undefined): string | undefined {
  if (ink === undefined) return undefined
  return 'fixed' in ink ? `#${ink.fixed.toLowerCase()}` : theme.find((t) => t.inChart === (otherNames[ink.theme] ?? ink.theme))?.colour
}
