import { at, child, element, elementsOf, type Element } from '@office/ooxml'
import { chainOf, textFamily, type Surroundings } from './inherit.ts'
import { order } from './order.data.ts'

const choices: readonly (readonly string[])[] = [
  ['a:buNone', 'a:buAutoNum', 'a:buChar', 'a:buBlip'], ['a:buClr', 'a:buClrTx'], ['a:buSzTx', 'a:buSzPct', 'a:buSzPts'], ['a:buFont', 'a:buFontTx'],
  ['a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:grpFill'], ['a:effectLst', 'a:effectDag'], ['a:uLnTx', 'a:uLn'], ['a:uFillTx', 'a:uFill'], ['a:noAutofit', 'a:normAutofit', 'a:spAutoFit'],
]
const rivals = (name: string): readonly string[] => choices.find((c) => c.includes(name)) ?? [name]
export function merged(under: Element | undefined, over: Element | undefined, sequence: readonly string[]): Element | undefined {
  if (under === undefined || over === undefined) return over ?? under
  const above = elementsOf(over), taken = new Set(above.flatMap((e) => rivals(e.name)))
  const together = [...elementsOf(under).filter((e) => !taken.has(e.name)), ...above.map((e) => (e.name === 'a:defRPr' ? merged(child(under, 'a:defRPr'), e, order.runSettings) ?? e : e))]
  return { name: over.name, attributes: { ...under.attributes, ...over.attributes }, children: [...together].sort((a, b) => sequence.indexOf(a.name) - sequence.indexOf(b.name)) }
}
const levels = [1, 2, 3, 4, 5, 6, 7, 8, 9] as const
const levelIn = (list: Element | undefined, level: number): Element | undefined => merged(renamed(child(list, 'a:defPPr'), level), child(list, `a:lvl${level}pPr`), order.paragraphSettings)
const renamed = (e: Element | undefined, level: number): Element | undefined => (e === undefined ? undefined : { ...e, name: `a:lvl${level}pPr` })

const everyLevel = (settings: Element | undefined): Element | undefined => (settings === undefined ? undefined : element('a:lstStyle', {}, levels.map((level) => element(`a:lvl${level}pPr`, {}, [settings]))))
function listsFor(around: Surroundings, shape: Element | undefined, style: Element | undefined): readonly (Element | undefined)[] {
  const chain = shape === undefined ? { shapes: [], type: undefined } : chainOf(around, shape), family = textFamily(chain.type), styles = child(around.master ?? (around.slide.name === 'p:sldMaster' ? around.slide : undefined), 'p:txStyles')
  const base = chain.type === undefined ? [] : [child(styles, family === 'title' ? 'p:titleStyle' : family === 'body' ? 'p:bodyStyle' : 'p:otherStyle')]
  const notes = around.slide.name === 'p:notes' ? [child(around.master, 'p:notesStyle')] : []
  return [child(styles, 'p:otherStyle'), child(around.main, 'p:defaultTextStyle'), ...base, ...notes, everyLevel(style), ...[...chain.shapes].reverse().map((s) => at(s, 'p:txBody', 'a:lstStyle'))]
}
export function styleLayers(around: Surroundings, shape: Element | undefined, style?: Element): readonly Element[] {
  const lists = listsFor(around, shape, style)
  return levels.map((level) => lists.reduce<Element | undefined>((now, list) => merged(now, levelIn(list, level), order.paragraphSettings), undefined) ?? element(`a:lvl${level}pPr`))
}
export function paragraphSettings(layers: readonly Element[], own: Element | undefined): Element {
  const level = Math.min(9, Math.max(1, Number(own?.attributes['lvl'] ?? 0) + 1)), base = layers[level - 1] ?? element('a:pPr')
  return { ...(merged(base, own, order.paragraphSettings) ?? base), name: 'a:pPr' }
}
export const runSettingsOver = (paragraph: Element, own: Element | undefined): Element => merged(child(paragraph, 'a:defRPr'), own, order.runSettings) ?? element('a:rPr')
