import { usePart } from '@office/draw/editor'
import type { DeckView } from './deck-view.ts'
import type { ThemeColour } from './shape-facts.ts'

export const useTheme = (view: DeckView): readonly ThemeColour[] => usePart(view.followers, 'state', () => view.facts.theme)
export const inkFor = (theme: readonly ThemeColour[], colour: string): string | { readonly theme: string } => { const found = theme.find((t) => t.colour === colour.toUpperCase()); return found === undefined ? colour.toUpperCase() : { theme: found.name } }
export const chartInkFor = (theme: readonly ThemeColour[], colour: string): { readonly theme: string } | { readonly fixed: string } => { const found = theme.find((t) => t.colour === colour.toUpperCase()); return found === undefined ? { fixed: colour.slice(1).toUpperCase() } : { theme: found.inChart } }
