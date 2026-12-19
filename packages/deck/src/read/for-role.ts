import { frozen, type ArtifactId, type KeptXml, type Recorded, type Role, type StoredEdit } from '@office/core'
import { chartSigners, Margin, type PictureCutter } from '@office/draw'
import { z } from 'zod'
import { isClean, mayGo } from '../file/clean-copy.ts'
import { isShownPlace, partsInUse, shownDeck } from '../file/shown-deck.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { slideAddress } from '../model/address.ts'
import { DeckChanges, type DeckChange } from '../model/changes.ts'
import { Deck, type DeckReader } from '../model/deck.ts'
import { notesOf } from '../model/notes.ts'
import { readKept } from '../model/parts.ts'
import { kindOfRelation, referencesIn } from '../model/relations.ts'
import { showsAll } from '../model/shown-shapes.ts'
import { ShapesSeen, shapesNamed } from './seen-before.ts'

export interface CopyOf { readonly role: Role; readonly from: ArtifactId; readonly cut?: PictureCutter | undefined; readonly title?: string | undefined }
export interface Guarded { readonly place: string; readonly what: string; readonly role: 'commenter' | 'editor'; readonly from: ArtifactId | undefined }
const changes = (role: Role): boolean => role === 'editor' || role === 'owner'
export const snapshotFor = (deck: DeckReader, role: Role, cut?: PictureCutter, title?: string): Uint8Array => saveSnapshot(changes(role) ? deck : shownDeck(deck, role === 'commenter' ? deck.margin.comments : [], cut, title))

export function copy(deck: DeckReader, { role, from, cut, title }: CopyOf): Uint8Array {
  if (!changes(role)) return saveSnapshot(shownDeck(deck, [], cut, title))
  const { links, sources, comments } = deck.margin
  return saveSnapshot(new Deck({
    title: deck.title, savedTitle: deck.savedTitle, main: deck.main, sections: deck.sections, slides: deck.slides.map((s) => (notesOf(deck, s.path) === '' ? s : { ...s, notesFrom: s.notesFrom ?? from })),
    parts: partsInUse(deck), margin: new Margin({ links, sources, comments: comments.map((c) => ({ ...c, from: c.from ?? from })) }),
  }))
}
export function guarded(deck: DeckReader): readonly Guarded[] {
  const notes = deck.slides.flatMap((s): readonly Guarded[] => (notesOf(deck, s.path) === '' ? [] : [{ place: `${slideAddress(deck, s)}/Notes`, what: 'speaker note', role: 'editor', from: s.notesFrom }]))
  return [...deck.margin.comments.map((c): Guarded => ({ place: deck.addressOf(c.at) ?? '', what: 'comment', role: 'commenter', from: c.from })), ...notes]
}

const aboutComments: ReadonlySet<string> = new Set(['addComment', 'replyToComment', 'editComment', 'resolveComment', 'deleteComment'])
const openFolder = /^ppt\/(slides|media)\//
function isWhole(changes: readonly DeckChange[]): boolean {
  const added = new Set<string>(changes.flatMap((c) => (c.kind === 'addPart' ? [c.path] : [])))
  const here = (xml: KeptXml | undefined): boolean => xml === undefined || referencesIn(readKept(xml)).every((r) => r.external || added.has(r.target) || kindOfRelation(r.type).startsWith('slide'))
  return changes.every((c) => (c.kind === 'addSlide' ? added.has(c.entry.path) : c.kind === 'shapePiece' || c.kind === 'slidePiece' || c.kind === 'addShape' || c.kind === 'addPart' ? here(c.xml) : true))
}
function isOpen(change: DeckChange): boolean {
  switch (change.kind) {
    case 'shapePiece': case 'slidePiece': case 'addShape': return isClean(readKept(change.xml))
    case 'addPart': return openFolder.test(change.path) && change.xml !== undefined && mayGo(change.type) && change.relations.every((r) => !r.external && kindOfRelation(r.type) === 'slideLayout') && isClean(readKept(change.xml))
    case 'copyPart': case 'dropPart': case 'chart': case 'partXml': case 'noteParagraph': case 'relate': return false
    case 'title': case 'removeShape': case 'moveShape': case 'addSlide': case 'removeSlide': case 'moveSlide': case 'setSections': case 'link': case 'source': return true
  }
}
const withoutOrigin = (change: DeckChange): DeckChange => { if (change.kind !== 'addSlide') return change; const { notesFrom: _from, ...entry } = change.entry; return { ...change, entry } }
function staysSeen(deck: DeckReader, seen: ShapesSeen, change: DeckChange): boolean {
  if (change.kind === 'shapePiece' && change.piece === 'about') return false
  if (change.kind === 'slidePiece' && change.piece === 'timing' && !seen.showsSlide(change.slide)) return false
  if (change.kind === 'addPart' && change.xml !== undefined && !showsAll(readKept(change.xml), deck.size)) return false
  return !('slide' in change) || shapesNamed(change).every((id) => seen.isSeen(change.slide, id))
}
const InComment = z.looseObject({ comment: z.string() }), AtPlace = z.looseObject({ at: z.string() }), OfSource = z.looseObject({ source: AtPlace })
function commentIsSeen(deck: DeckReader, recorded: unknown): boolean {
  const on = InComment.safeParse(recorded), own = AtPlace.safeParse(recorded), at = on.success ? deck.margin.comments.find((c) => c.id === on.data.comment)?.at : own.success ? own.data.at : undefined
  return at !== undefined && isShownPlace(deck, at)
}
const marginIsSeen = (deck: DeckReader) => (change: DeckChange): boolean => (change.kind === 'link' ? change.link === undefined || isShownPlace(deck, change.link.at) : change.kind === 'source' ? change.source === undefined || isShownPlace(deck, change.source.at) : true)
export function changeFor(recorded: Recorded, role: Role, deck: DeckReader): Recorded | 'open it again' {
  if (changes(role)) return recorded
  const edits: StoredEdit[] = [], seen = new ShapesSeen(deck, recorded)
  for (const edit of recorded.edits) {
    if (edit.edit === 'setNotes' || role === 'viewer' && aboutComments.has(edit.edit)) continue
    if (aboutComments.has(edit.edit)) { if (edit.edit === 'deleteComment' || commentIsSeen(deck, edit.recorded)) edits.push(edit); continue }
    if (edit.edit === 'citeSource' || edit.edit === 'removeSource') { const named = OfSource.safeParse(edit.recorded); if (!named.success || isShownPlace(deck, named.data.source.at)) edits.push(edit); continue }
    const read = DeckChanges.safeParse(edit.recorded)
    if (!read.success || !read.data.changes.every((c) => isOpen(c) && staysSeen(deck, seen, c)) || !isWhole(read.data.changes)) return 'open it again'
    edits.push({ ...edit, recorded: { ...read.data, changes: read.data.changes.filter(marginIsSeen(deck)).map(withoutOrigin) } })
  }
  return frozen({ ...recorded, edits, undo: [], resultsBefore: undefined })
}
const By = z.looseObject({ by: z.string().regex(/^u_/) }), InSource = z.looseObject({ source: By }), InChanges = z.looseObject({ changes: z.array(z.looseObject({ link: z.looseObject({ confirmedBy: z.string().optional() }).optional(), source: By.optional() })) })
export const signedBy = (edits: readonly StoredEdit[]): readonly string[] => edits.flatMap(({ recorded }) => {
  const own = By.safeParse(recorded), source = InSource.safeParse(recorded), inside = InChanges.safeParse(recorded)
  return [...(own.success ? [own.data.by] : []), ...(source.success ? [source.data.source.by] : []), ...(inside.success ? inside.data.changes : []).flatMap((c) => c.link?.confirmedBy ?? []), ...chartSigners(recorded)]
})
