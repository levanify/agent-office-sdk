import type { ArtifactId, Recorded, Role, StoredEdit } from '@office/core'
import { chartSigners, Margin, type PictureCutter } from '@office/draw'
import { z } from 'zod'
import { partsInUse, shownDeck } from '../model/shown-deck.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { shapeAddress, slideAddress } from '../model/address.ts'
import { Deck, type DeckReader } from '../model/deck.ts'
import { embeddedIn } from '../model/embedded-files.ts'
import { notesOf } from '../model/notes.ts'
import { isEmbedded } from '../model/parts.ts'
import { shapesOn } from '../model/shapes.ts'
import { seenChanges } from './seen-changes.ts'

export interface CopyOf {
  readonly role: Role
  readonly from: ArtifactId
  readonly cut?: PictureCutter | undefined
  readonly title?: string | undefined
}
export interface Guarded {
  readonly place: string
  readonly what: string
  readonly role: 'commenter' | 'editor'
  readonly from: ArtifactId | undefined
}
const changes = (role: Role): boolean => role === 'editor' || role === 'owner'
export const snapshotFor = (deck: DeckReader, role: Role, cut?: PictureCutter, title?: string): Uint8Array =>
  saveSnapshot(changes(role) ? deck : shownDeck(deck, role === 'commenter' ? deck.margin.comments : [], cut, title))

export function copy(deck: DeckReader, { role, from, cut, title }: CopyOf): Uint8Array {
  if (!changes(role)) return saveSnapshot(shownDeck(deck, [], cut, title))
  const { links, sources, comments } = deck.margin
  return saveSnapshot(
    new Deck({
      title: deck.title,
      savedTitle: deck.savedTitle,
      main: deck.main,
      sections: deck.sections,
      slides: deck.slides.map((s) => (notesOf(deck, s.path) === '' ? s : { ...s, notesFrom: s.notesFrom ?? from })),
      parts: new Map(
        [...partsInUse(deck)].map(([path, part]) => [
          path,
          isEmbedded(part) ? { ...part, from: part.from ?? from } : part,
        ]),
      ),
      margin: new Margin({ links, sources, comments: comments.map((c) => ({ ...c, from: c.from ?? from })) }),
    }),
  )
}
export function guarded(deck: DeckReader): readonly Guarded[] {
  const notes = deck.slides.flatMap((s): readonly Guarded[] =>
    notesOf(deck, s.path) === ''
      ? []
      : [{ place: `${slideAddress(deck, s)}/Notes`, what: 'speaker note', role: 'editor', from: s.notesFrom }],
  )
  const books = deck.slides.flatMap((s) =>
    shapesOn(deck.tree(s.path))
      .filter((shape) => shape.kind !== 'group')
      .flatMap((shape) =>
        embeddedIn(deck, [shape.element]).map((from): Guarded => ({
          place: shapeAddress(deck, s, shape),
          what: 'workbook',
          role: 'editor',
          from,
        })),
      ),
  )
  return [
    ...deck.margin.comments.map((c): Guarded => ({
      place: deck.addressOf(c.at) ?? '',
      what: 'comment',
      role: 'commenter',
      from: c.from,
    })),
    ...notes,
    ...books,
  ]
}

export const changeFor = (recorded: Recorded, role: Role, deck: DeckReader): Recorded | 'open it again' =>
  changes(role) ? recorded : seenChanges(recorded, role, deck)
const By = z.looseObject({ by: z.string() }),
  Signed = z.looseObject({ by: z.string(), byName: z.string() }),
  InSource = z.looseObject({ source: By }),
  InChanges = z.looseObject({
    changes: z.array(
      z.looseObject({ link: z.looseObject({ confirmedBy: z.string().optional() }).optional(), source: By.optional() }),
    ),
  })
export const signedBy = (edits: readonly StoredEdit[]): readonly string[] =>
  edits.flatMap(({ recorded }) => {
    const own = Signed.safeParse(recorded),
      source = InSource.safeParse(recorded),
      inside = InChanges.safeParse(recorded)
    return [
      ...(own.success ? [own.data.by] : []),
      ...(source.success ? [source.data.source.by] : []),
      ...(inside.success ? inside.data.changes : []).flatMap((c) => c.link?.confirmedBy ?? []),
      ...chartSigners(recorded),
    ]
  })
