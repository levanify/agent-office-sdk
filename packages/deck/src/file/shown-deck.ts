import { Margin, type Comment } from '@office/draw'
import { Deck, type DeckReader } from '../model/deck.ts'
import { withTree, type Part } from '../model/parts.ts'
import { cleanPart, cleanRoot } from './clean-copy.ts'
import { contentTypes, rootPart } from './read-deck.ts'
import { targetsOf } from './write-deck.ts'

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
export function shownDeck(deck: DeckReader, comments: readonly Comment[]): Deck {
  const { root, core, corePath } = cleanRoot(deck), made = new Map<string, Part>([[rootPart, root], [corePath, core]])
  const parts = reached(deck, [rootPart], (path) => {
    const own = made.get(path), part = own === undefined ? deck.part(path) : undefined, tree = part === undefined || !part.type.endsWith('xml') || part.type === 'image/svg+xml' ? undefined : deck.tree(path)
    return own ?? (part === undefined ? undefined : cleanPart(tree === undefined ? part : withTree(part, tree), deck))
  })
  const { links, sources } = deck.margin, slides = deck.slides.map(({ id, path, number, section }) => ({ id, path, number, section }))
  return new Deck({ title: deck.title, savedTitle: deck.title, main: deck.main, slides, sections: deck.sections, parts, margin: new Margin({ links, sources, comments }) })
}
