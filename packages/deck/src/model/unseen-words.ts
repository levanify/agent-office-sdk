import { child, elementsOf, everyElement, isElement, mapElements, textOf, withChildren, type Element } from '@office/ooxml'
import { paletteOf, type Palette } from './colour.ts'
import { surroundings, type Surroundings } from './inherit.ts'
import type { DeckReader } from './deck.ts'
import { fillIn, readFill } from './read-fill.ts'
import { paragraphText } from './text-body.ts'
import { paragraphSettings, runSettingsOver, styleLayers } from './text-layers.ts'

const settingNames: ReadonlySet<string> = new Set(['a:rPr', 'a:defRPr']), weaker: ReadonlySet<string> = new Set(['a:alpha', 'a:alphaMod', 'a:alphaOff'])
const mayHideWords = (tree: Element | undefined): boolean => tree !== undefined && [...everyElement(tree)].some((e) => settingNames.has(e.name) && elementsOf(e).some((c) => c.name === 'a:noFill' || (c.name === 'a:solidFill' && [...everyElement(c)].some((x) => weaker.has(x.name)))))
const isDrawn = (fill: Element | undefined, palette: Palette): boolean => { const read = fill === undefined ? undefined : readFill(fill, palette); return read === undefined || (read.kind === 'solid' ? read.ink.opacity > 0 : read.kind !== 'none') }
function isSeen(settings: Element, palette: Palette): boolean {
  const line = fillIn(child(settings, 'a:ln'))
  return child(settings, 'a:hlinkClick') !== undefined || isDrawn(fillIn(settings), palette) || (line !== undefined && isDrawn(line, palette))
}
const veiled = (run: Element): Element => withChildren(run, run.children.map((c) => (isElement(c) && c.name === 'a:t' ? withChildren(c, [textOf(c).replace(/\S/gu, '\u00A0')]) : c)))

export function withoutUnseenWords(tree: Element, deck: DeckReader, path: string): Element {
  const around = surroundings(deck, path)
  if (around === undefined || ![tree, around.layout, around.master, around.main].some(mayHideWords)) return tree
  const palette = paletteOf(around)
  const inBody = (body: Element, shape: Element | undefined, near: Surroundings): Element => {
    const layers = styleLayers(near, shape)
    return withChildren(body, body.children.map((p) => {
      if (!isElement(p) || p.name !== 'a:p') return p
      const settings = paragraphSettings(layers, child(p, 'a:pPr'))
      return withChildren(p, p.children.map((r) => (!isElement(r) || (r.name !== 'a:r' && r.name !== 'a:fld') || isSeen(runSettingsOver(settings, child(r, 'a:rPr')), palette) ? r : veiled(r))))
    }))
  }
  return mapElements(tree, (e) => {
    const own = e.name === 'p:sp' ? child(e, 'p:txBody') : e.name === 'a:tc' ? child(e, 'a:txBody') : undefined
    return own === undefined ? e : withChildren(e, e.children.map((c) => (c === own ? inBody(own, e.name === 'p:sp' ? e : undefined, around) : c)))
  })
}
export const hasUnseenWords = (deck: DeckReader, path: string): boolean => { const tree = deck.tree(path); return tree !== undefined && JSON.stringify(withoutUnseenWords(tree, deck, path)) !== JSON.stringify(tree) }

const keptInPrompt: ReadonlySet<string> = new Set(['a:pPr', 'a:endParaRPr'])
export const withoutWords = (shape: Element): Element => mapElements(shape, (e) => (e.name !== 'a:p' ? e : withChildren(e, e.children.filter((c) => isElement(c) && (keptInPrompt.has(c.name) || (c.name === 'a:fld' && c.attributes['type'] === 'slidenum'))))))
export function onlyWordsOf(tree: Element, drawn: Element | undefined): Element {
  const said = new Set(drawn === undefined ? [] : [...everyElement(drawn)].filter((e) => e.name === 'a:p').map(paragraphText))
  return mapElements(tree, (e) => (e.name === 'a:p' && !said.has(paragraphText(e)) ? withoutWords(e) : e))
}
