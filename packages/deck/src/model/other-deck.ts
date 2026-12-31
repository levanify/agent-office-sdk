import { Schema } from 'effect'
import { ArtifactId, refuse, type Context, type PictureCutter, type Refusal } from '@office/core'
import { isEmptyPicture } from '@office/draw'
import { at, everyElement, textOf, type Element } from '@office/ooxml'
import { placeAt } from './address.ts'
import type { Stayed } from './changes.ts'
import { Deck, type DeckReader } from './deck.ts'
import { embeddedIn } from './embedded-files.ts'
import { ownId } from './names.ts'
import { readReference } from './relations.ts'
import { notesOf } from './notes.ts'
import { shapesOn, type ShapeView } from './shapes.ts'
import type { SlideEntry } from './slides.ts'
import { shownDeck } from './shown-deck.ts'

export interface From {
  readonly artifact: string
  readonly revision: number
}
export interface OtherDeck {
  readonly deck: Deck
  readonly artifact: ArtifactId
  readonly allMayEdit: (artifact: string) => boolean
  readonly cut: PictureCutter | undefined
}
export interface Taken {
  readonly deck: DeckReader
  readonly artifact: ArtifactId
  readonly stayed: readonly Stayed[]
}

export function otherDeck(from: From, context: Context): OtherDeck | Refusal<'invalid'> {
  const other = context.source?.(from.artifact, from.revision)
  return other?.file instanceof Deck
    ? {
        deck: other.file,
        artifact: Schema.decodeUnknownSync(ArtifactId)(from.artifact),
        allMayEdit: other.allMayEdit,
        cut: context.cut,
      }
    : refuse('invalid', 'That version of the deck cannot be opened. Read that deck again, and send its revision')
}

const wordsIn = (shapes: readonly ShapeView[]): string =>
  shapes
    .flatMap((s) => [...everyElement(s.shown)])
    .flatMap((e) => (e.name === 'a:t' ? [textOf(e)] : []))
    .join('\n')
const isCropped = (e: Element): boolean =>
  (e.name === 'a:srcRect' && Object.values(e.attributes).some((v) => Number.parseFloat(v) > 0)) ||
  (e.name === 'a:fillRect' && Object.values(e.attributes).some((v) => Number.parseFloat(v) < 0))
const cropsIn = (e: Element | undefined): boolean => e !== undefined && [...everyElement(e)].some(isCropped)
function lacksPicture(deck: DeckReader, whole: Element | undefined): boolean {
  return (
    whole !== undefined &&
    [...everyElement(whole)].some((e) =>
      Object.values(e.attributes).some((value) => {
        const r = readReference(value),
          its = r === undefined || r.external ? undefined : deck.part(r.target)?.content
        return its?.kind === 'bytes' && isEmptyPicture(its.bytes)
      }),
    )
  )
}

export function taken(other: OtherDeck, slide: SlideEntry, shapes?: readonly ShapeView[]): Taken {
  const { deck, artifact, allMayEdit, cut } = other,
    ids = shapes === undefined ? undefined : new Set<string>(shapes.map((s) => s.id))
  const isTaken = (s: ShapeView): boolean =>
    ids === undefined || ids.has(s.id) || s.groups.some((g) => ids.has(g.attributes[ownId] ?? ''))
  const within = (its: DeckReader): readonly ShapeView[] =>
      shapesOn(its.tree(slide.path)).filter((s) => s.kind !== 'group' && isTaken(s)),
    here = within(deck),
    books = embeddedIn(
      deck,
      here.map((s) => s.element),
    )
  const isCommented = deck.margin.comments.some((c) => {
    const place = placeAt(deck, c.at)
    return place?.slide.id === slide.id && (place.shape === undefined ? ids === undefined : isTaken(place.shape))
  })
  const always: readonly Stayed[] = [
    ...(ids === undefined && notesOf(deck, slide.path) !== '' && !allMayEdit(slide.notesFrom ?? artifact)
      ? ['notes' as const]
      : []),
    ...(isCommented ? ['comments' as const] : []),
  ]
  if (allMayEdit(artifact) && books.every((from) => from === undefined || allMayEdit(from)))
    return { deck, artifact, stayed: always }
  const only = deck.copied()
  only.putSlides([slide])
  const shown = shownDeck(only, [], cut),
    there = within(shown),
    backOf = (its: DeckReader): Element | undefined => {
      const tree = its.tree(slide.path)
      return ids !== undefined || tree === undefined ? undefined : at(tree, 'p:cSld', 'p:bg')
    }
  const layout = ids === undefined ? shown.related(slide.path, 'slideLayout') : undefined,
    master = layout === undefined ? undefined : shown.related(layout, 'slideMaster'),
    designs = [layout, master].map((path) => (path === undefined ? undefined : shown.tree(path))),
    before = new Map(here.map((s) => [s.id, s.shown]))
  const pictures = [[backOf(deck), backOf(shown)], ...there.map((s) => [before.get(s.id), s.shown])].map(
    ([was, now]) => ({ isCut: cropsIn(was), isEmpty: lacksPicture(shown, now) }),
  )
  return {
    deck: shown,
    artifact,
    stayed: [
      ...always,
      ...(books.length > 0 ? ['books' as const] : []),
      ...(there.length !== here.length || wordsIn(there) !== wordsIn(here) ? ['hidden' as const] : []),
      ...(pictures.some((p) => p.isCut && !p.isEmpty) ? ['cut off' as const] : []),
      ...(pictures.some((p) => p.isEmpty) || designs.some((d) => lacksPicture(shown, d)) ? ['pictures' as const] : []),
    ],
  }
}
