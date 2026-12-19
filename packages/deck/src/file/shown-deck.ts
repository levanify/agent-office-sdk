import { isNotForAll, Margin, type Comment, type PictureCutter } from '@office/draw'
import { UserText } from '@office/core'
import { everyElement, textForAll } from '@office/ooxml'
import { placeAt } from '../model/address.ts'
import { cellPlace } from '../model/cells.ts'
import { Deck, type DeckReader } from '../model/deck.ts'
import { marksIn } from '../model/link-fields.ts'
import { bytesPart, withTree, type Part } from '../model/parts.ts'
import { bodyIn } from '../model/shape-body.ts'
import { isPartlyShown, movedNumbers, showsAll } from '../model/shown-shapes.ts'
import { isCovered } from '../model/table-cells.ts'
import { tableIn } from '../model/table-ids.ts'
import type { Section } from '../model/slides.ts'
import { hasUnseenWords } from '../model/unseen-words.ts'
import { CleanCopy, cleanRoot } from './clean-copy.ts'
import { contentTypes, rootPart } from './read-deck.ts'
import { mainTree, targetsOf } from './write-deck.ts'

function reached(deck: DeckReader, start: readonly string[], show: (path: string) => Part | undefined): ReadonlyMap<string, Part> {
  const parts = new Map<string, Part>(), here = new Set<string>(deck.slides.map((s) => s.path)), waiting = [...start, deck.main, ...here]
  const removed = (path: string): boolean => /presentationml\.slide\+xml/.test(deck.part(path)?.type ?? '') && !here.has(path)
  for (let path = waiting.pop(); path !== undefined; path = waiting.pop()) {
    const part = parts.has(path) ? undefined : show(path)
    if (part === undefined) continue
    parts.set(path, part)
    waiting.push(...targetsOf(part).filter((target) => !removed(target)))
  }
  return parts
}
export function partsInUse(deck: DeckReader): ReadonlyMap<string, Part> {
  return reached(deck, [rootPart, ...deck.paths.filter((path) => path === contentTypes || deck.part(path)?.loose === true)], deck.part)
}
export const hidesNothing = (deck: DeckReader): boolean => deck.slides.every((s) => { const tree = deck.tree(s.path); return tree === undefined || (![...everyElement(tree)].some(isNotForAll) && showsAll(tree, deck.size) && !hasUnseenWords(deck, s.path)) })
export function isShownPlace(deck: DeckReader, anchor: string): boolean {
  const place = placeAt(deck, anchor), tree = place === undefined ? undefined : deck.tree(place.slide.path)
  if (place === undefined || tree === undefined || place.notes) return false
  const { shape, cell, mark } = place
  if (shape === undefined) return true
  if (!isPartlyShown(shape.element, shape.groups, deck.size, movedNumbers(tree))) return false
  const table = cell === undefined ? undefined : tableIn(shape.shown), at = table === undefined || cell === undefined ? undefined : cellPlace(table, cell)
  return (cell === undefined || (at !== undefined && !isCovered(at.element))) && (mark === undefined || marksIn(bodyIn(shape, cell)).includes(mark))
}
export const sectionsForAll = (deck: DeckReader): readonly Section[] => deck.sections.map((s) => ({ ...s, name: UserText.parse(textForAll(s.name) ?? 'Section') }))
export function shownDeck(deck: DeckReader, comments: readonly Comment[], cut?: PictureCutter | 'left whole', title = deck.title): Deck {
  const copy = new CleanCopy(deck, cut)
  const { root, core, corePath } = cleanRoot(deck, title), made = new Map<string, Part>([[rootPart, root], [corePath, core]])
  const parts = reached(deck, [rootPart], (path) => {
    const picture = copy.pictures.get(path), own = made.get(path) ?? (picture === undefined ? undefined : bytesPart(picture.type, picture.bytes)), part = own === undefined ? deck.part(path) : undefined, tree = part === undefined || !part.type.endsWith('xml') || part.type === 'image/svg+xml' ? undefined : path === deck.main ? mainTree(deck) : deck.tree(path)
    return own ?? (part === undefined ? undefined : copy.part(tree === undefined ? part : withTree(part, tree), path))
  })
  const { links, sources } = deck.margin, slides = deck.slides.map(({ id, path, number, section }) => ({ id, path, number, section }))
  const isShown = (x: { readonly at: string }): boolean => isShownPlace(deck, x.at)
  return new Deck({ title, savedTitle: title, main: deck.main, slides, sections: sectionsForAll(deck), parts, margin: new Margin({ links: links.filter(isShown), sources: sources.filter(isShown), comments: comments.filter(isShown) }) })
}
