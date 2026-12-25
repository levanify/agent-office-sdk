import type { ArtifactId, Recorded, Role, StoredEdit } from '@office/core'
import { chartSigners, Margin, type PictureCutter } from '@office/draw'
import { z } from 'zod'
import { shownDoc, type ShownDoc } from '../file/shown-doc.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { Doc, type DocReader } from '../model/doc.ts'
import { beforeIt, partsOf, seenChanges } from './seen-changes.ts'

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
export const changes = (role: Role): boolean => role === 'editor' || role === 'owner'
const shownTo = (doc: DocReader, role: Role, cut?: PictureCutter, title?: string): ShownDoc =>
  shownDoc(doc, { comments: role === 'commenter', cut, title })
export const readerFor = (doc: DocReader, role: Role): DocReader => (changes(role) ? doc : shownTo(doc, role).doc)
export const snapshotFor = (doc: DocReader, role: Role, cut?: PictureCutter, title?: string): Uint8Array =>
  saveSnapshot(changes(role) ? doc : shownTo(doc, role, cut, title).doc)

export function copy(doc: DocReader, { role, from, cut, title }: CopyOf): Uint8Array {
  if (!changes(role)) return saveSnapshot(shownDoc(doc, { comments: false, cut, title }).doc)
  const { links, sources, comments } = doc.margin,
    originals = new Map(
      doc.paths.flatMap((path) => {
        const bytes = doc.original(path)
        return bytes === undefined ? [] : [[path, bytes] as const]
      }),
    )
  return saveSnapshot(
    new Doc({
      title: doc.title,
      savedTitle: doc.savedTitle,
      main: doc.main,
      parts: partsOf(doc),
      originals,
      margin: new Margin({ links, sources, comments: comments.map((c) => ({ ...c, from: c.from ?? from })) }),
    }),
  )
}
export const guarded = (doc: DocReader): readonly Guarded[] =>
  doc.margin.comments.map((c) => ({
    place: doc.addressOf(c.at) ?? '',
    what: 'comment',
    role: 'commenter',
    from: c.from,
  }))

export function changeFor(recorded: Recorded, role: Role, after: DocReader): Recorded | 'open it again' {
  if (changes(role)) return recorded
  const before = beforeIt(after, recorded)
  return before === undefined ? 'open it again' : seenChanges(recorded, shownTo(before, role), shownTo(after, role))
}
const By = z.looseObject({ by: z.string() }),
  Signed = z.looseObject({ by: z.string(), byName: z.string() }),
  InSource = z.looseObject({ source: By })
const InSteps = z.looseObject({
  steps: z.array(
    z.looseObject({ link: z.nullish(z.looseObject({ confirmedBy: z.string().optional() })), source: z.nullish(By) }),
  ),
})
export const signedBy = (edits: readonly StoredEdit[]): readonly string[] =>
  edits.flatMap(({ recorded }) => {
    const own = Signed.safeParse(recorded),
      source = InSource.safeParse(recorded),
      inside = InSteps.safeParse(recorded)
    return [
      ...(own.success ? [own.data.by] : []),
      ...(source.success ? [source.data.source.by] : []),
      ...(inside.success
        ? inside.data.steps.flatMap((s) => [
            ...(s.link?.confirmedBy === undefined ? [] : [s.link.confirmedBy]),
            ...(s.source?.by === undefined ? [] : [s.source.by]),
          ])
        : []),
      ...chartSigners(recorded),
    ]
  })
