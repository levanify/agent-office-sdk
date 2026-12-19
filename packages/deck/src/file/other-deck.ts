import { ArtifactId, refuse, type Context, type Refusal } from '@office/core'
import { everyElement, type Element } from '@office/ooxml'
import type { Stayed } from '../model/changes.ts'
import { Deck, type DeckReader } from '../model/deck.ts'
import { embeddedIn } from '../model/embedded-files.ts'
import { ownId } from '../model/names.ts'
import { notesOf } from '../model/notes.ts'
import { shapesOn, type ShapeView } from '../model/shapes.ts'
import type { SlideEntry } from '../model/slides.ts'
import { shownDeck } from './shown-deck.ts'

export interface From { readonly artifact: string; readonly revision: number }
export interface OtherDeck { readonly deck: Deck; readonly artifact: ArtifactId; readonly allMayEdit: (artifact: string) => boolean }
export interface Taken { readonly deck: DeckReader; readonly artifact: ArtifactId; readonly stayed: readonly Stayed[] }

export function otherDeck(from: From, context: Context): OtherDeck | Refusal<'invalid'> {
  const other = context.source?.(from.artifact, from.revision)
  return other?.file instanceof Deck ? { deck: other.file, artifact: ArtifactId.parse(from.artifact), allMayEdit: other.allMayEdit } : refuse('invalid', 'That version of the deck cannot be opened. Read that deck again, and send its revision')
}

const wordsIn = (shapes: readonly ShapeView[]): string => shapes.flatMap((s) => [...everyElement(s.shown)]).flatMap((e) => (e.name === 'a:t' ? e.children : [])).join('\n')
const isCropped = (e: Element): boolean => e.name === 'a:srcRect' && Object.values(e.attributes).some((v) => v !== undefined && Number.parseFloat(v) > 0)

export function taken(other: OtherDeck, slide: SlideEntry, shapes?: readonly ShapeView[]): Taken {
  const { deck, artifact, allMayEdit } = other, ids = shapes === undefined ? undefined : new Set<string>(shapes.map((s) => s.id))
  const within = (its: DeckReader): readonly ShapeView[] => shapesOn(its.tree(slide.path)).filter((s) => s.kind !== 'group' && (ids === undefined || ids.has(s.id) || s.groups.some((g) => ids.has(g.attributes[ownId] ?? ''))))
  const here = within(deck), books = embeddedIn(deck, here.map((s) => s.element)), notes: readonly Stayed[] = ids === undefined && notesOf(deck, slide.path) !== '' && !allMayEdit(slide.notesFrom ?? artifact) ? ['notes'] : []
  if (allMayEdit(artifact) && books.every((from) => from === undefined || allMayEdit(from))) return { deck, artifact, stayed: notes }
  const only = deck.copied()
  only.putSlides([slide])
  const shown = shownDeck(only, [], 'left whole'), there = within(shown)
  return { deck: shown, artifact, stayed: [
    ...notes, ...(books.length > 0 ? ['books' as const] : []), ...(there.length !== here.length || wordsIn(there) !== wordsIn(here) ? ['hidden' as const] : []),
    ...(there.some((s) => [...everyElement(s.shown)].some(isCropped)) ? ['cropped' as const] : []),
  ] }
}
