import {
  child,
  elementsOf,
  everyElement,
  isElement,
  mapElements,
  textOf,
  withChildren,
  type Element,
} from '@office/ooxml'
import { paletteOf, type Palette } from './colour.ts'
import { surroundings, type Surroundings } from './inherit.ts'
import type { DeckReader } from './deck.ts'
import { fillIn, readFill } from './read-fill.ts'
import { paragraphText } from './text-body.ts'
import { paragraphSettings, runSettingsOver, styleLayers } from './text-layers.ts'

const settingNames: ReadonlySet<string> = new Set(['a:rPr', 'a:defRPr']),
  weaker: ReadonlySet<string> = new Set(['a:alpha', 'a:alphaMod', 'a:alphaOff'])
const mayHideWords = (tree: Element | undefined): boolean =>
  tree !== undefined &&
  [...everyElement(tree)].some(
    (e) =>
      settingNames.has(e.name) &&
      elementsOf(e).some(
        (c) =>
          c.name === 'a:noFill' || (c.name === 'a:solidFill' && [...everyElement(c)].some((x) => weaker.has(x.name))),
      ),
  )
const isDrawn = (fill: Element | undefined, palette: Palette): boolean => {
  const read = fill === undefined ? undefined : readFill(fill, palette)
  return read === undefined || (read.kind === 'solid' ? read.ink.opacity > 0 : read.kind !== 'none')
}
function isSeen(settings: Element, palette: Palette): boolean {
  const line = fillIn(child(settings, 'a:ln'))
  return (
    child(settings, 'a:hlinkClick') !== undefined ||
    isDrawn(fillIn(settings), palette) ||
    (line !== undefined && isDrawn(line, palette))
  )
}
const veiled = (run: Element): Element =>
  withChildren(
    run,
    run.children.map((c) =>
      isElement(c) && (c.name === 'a:t' || c.name === 'm:t')
        ? withChildren(c, [textOf(c).replace(/\S/gu, '\u00A0')])
        : c,
    ),
  )

function seenIn(body: Element, shape: Element | undefined, near: Surroundings, palette: Palette): Element {
  const layers = styleLayers(near, shape)
  return withChildren(
    body,
    body.children.map((p) => {
      if (!isElement(p) || p.name !== 'a:p') return p
      const settings = paragraphSettings(layers, child(p, 'a:pPr')),
        seen = (r: Element): Element => (isSeen(runSettingsOver(settings, child(r, 'a:rPr')), palette) ? r : veiled(r))
      return withChildren(
        p,
        p.children.map((r) =>
          !isElement(r)
            ? r
            : r.name === 'a:r' || r.name === 'a:fld'
              ? seen(r)
              : r.name === 'a14:m'
                ? mapElements(r, (e) => (e.name === 'm:r' ? seen(e) : e))
                : r,
        ),
      )
    }),
  )
}
export function withoutUnseenWords(tree: Element, deck: DeckReader, path: string): Element {
  const around = surroundings(deck, path)
  if (around === undefined || ![tree, around.layout, around.master, around.main].some(mayHideWords)) return tree
  const palette = paletteOf(around)
  return mapElements(tree, (e) => {
    const own = e.name === 'p:sp' ? child(e, 'p:txBody') : e.name === 'a:tc' ? child(e, 'a:txBody') : undefined
    return own === undefined
      ? e
      : withChildren(
          e,
          e.children.map((c) => (c === own ? seenIn(own, e.name === 'p:sp' ? e : undefined, around, palette) : c)),
        )
  })
}
export const hasUnseenWords = (deck: DeckReader, path: string): boolean => {
  const tree = deck.tree(path)
  return tree !== undefined && JSON.stringify(withoutUnseenWords(tree, deck, path)) !== JSON.stringify(tree)
}

const keptInPrompt: ReadonlySet<string> = new Set(['a:pPr', 'a:endParaRPr'])
export const withoutWords = (shape: Element): Element =>
  mapElements(shape, (e) =>
    e.name !== 'a:p'
      ? e
      : withChildren(
          e,
          e.children.filter(
            (c) =>
              isElement(c) && (keptInPrompt.has(c.name) || (c.name === 'a:fld' && c.attributes['type'] === 'slidenum')),
          ),
        ),
  )
const wordsAndFormulas = (p: Element): string =>
  `${paragraphText(p)}${[...everyElement(p)]
    .filter((e) => e.name === 'm:t')
    .map(textOf)
    .join('')}`
const saidIn = (tree: Element): readonly string[] =>
  [...everyElement(tree)].filter((e) => e.name === 'a:p').map(wordsAndFormulas)
export const hasWords = (tree: Element): boolean => saidIn(tree).some((said) => said.trim() !== '')
export function onlyWordsOf(tree: Element, drawn: Element): Element {
  const said = new Set(saidIn(drawn))
  return mapElements(tree, (e) => (e.name === 'a:p' && !said.has(wordsAndFormulas(e)) ? withoutWords(e) : e))
}
const ownItems: ReadonlySet<string> = new Set(['node', 'asst'])
export function wordsOfItems(data: Element, deck: DeckReader, slide: string | undefined): Element {
  const around = slide === undefined ? undefined : surroundings(deck, slide),
    palette = around === undefined ? undefined : paletteOf(around)
  return mapElements(data, (e) => {
    if (e.name !== 'dgm:pt') return e
    if (around === undefined || palette === undefined || !ownItems.has(e.attributes['type'] ?? 'node'))
      return withoutWords(e)
    return withChildren(
      e,
      e.children.map((c) => (isElement(c) && c.name === 'dgm:t' ? seenIn(c, undefined, around, palette) : c)),
    )
  })
}
