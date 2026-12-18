import type { StyleSheet } from '../model/style-sheet.ts'
import { usualStyles } from './names.data.ts'

const hidden = /^(?:toc \d|index |table of |header|footer|footnote text|endnote text|balloon text|comment |annotation )/i
const themed = [['dark1', 'dk1'], ['light1', 'lt1'], ['dark2', 'dk2'], ['light2', 'lt2'], ['accent1', 'accent1'], ['accent2', 'accent2'], ['accent3', 'accent3'], ['accent4', 'accent4'], ['accent5', 'accent5'], ['accent6', 'accent6']] as const
export const styleSays = (name: string): string => usualStyles.find((u) => u.toLowerCase() === name.toLowerCase()) ?? name.replace(/^heading (?=\d$)/, 'Heading ')
export interface ThemeInk { readonly name: (typeof themed)[number][0]; readonly colour: string }
export interface StyleFacts { readonly names: readonly string[]; readonly own: readonly string[]; readonly tables: readonly string[]; readonly theme: readonly ThemeInk[]; readonly swatches: readonly string[] }
export class StyleNames {
  #from: StyleSheet | undefined
  #known: StyleFacts = { names: [], own: [], tables: [], theme: [], swatches: [] }
  readonly read = (sheet: StyleSheet): StyleFacts => {
    if (this.#from === sheet) return this.#known
    const own = sheet.all.filter((s) => s.kind === 'paragraph' && (s.shown || s.standard) && !hidden.test(s.name)).map((s) => styleSays(s.name)), has = (name: string): boolean => own.includes(name), rank = (name: string): number => { const at = usualStyles.findIndex((u) => u.toLowerCase() === name.toLowerCase()); return at < 0 ? usualStyles.length : at }
    const names = [...own, ...usualStyles.filter((name) => !has(name))].map((name, i) => ({ name, i })).toSorted((a, b) => rank(a.name) * 10_000 + a.i - rank(b.name) * 10_000 - b.i).map((x) => x.name)
    const theme = themed.flatMap(([name, slot]) => { const colour = sheet.theme.colours.get(slot); return colour === undefined ? [] : [{ name, colour: `#${colour}` }] }), made = { names, own, tables: sheet.all.filter((s) => s.kind === 'table').map((s) => s.name), theme, swatches: [...new Set(theme.map((t) => t.colour))] }, same = JSON.stringify(made) === JSON.stringify(this.#known)
    this.#from = sheet
    return same ? this.#known : this.#known = made
  }
}
export const inkFor = ({ theme }: StyleFacts, colour: string): string | { readonly theme: ThemeInk['name'] } => { const found = theme.find((t) => t.colour === colour.toUpperCase()); return found === undefined ? colour.toUpperCase() : { theme: found.name } }
