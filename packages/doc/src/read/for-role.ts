import { CommentId, frozen, UserText, type ArtifactId, type Recorded, type Role, type StoredEdit } from '@office/core'
import { chartSigners, Margin, MarginChange, Source, type PictureCutter } from '@office/draw'
import { z } from 'zod'
import { hidesNothing, isPlainPlace, shownDoc } from '../file/shown-doc.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { Doc, type DocReader } from '../model/doc.ts'
import type { Part } from '../model/parts.ts'
import { SettledBlocks } from '../model/reference-numbers.ts'
import { Steps, type Step } from '../model/steps.ts'

export interface CopyOf { readonly role: Role; readonly from: ArtifactId; readonly cut?: PictureCutter | undefined; readonly title?: string | undefined }
export interface Guarded { readonly place: string; readonly what: string; readonly role: 'commenter' | 'editor'; readonly from: ArtifactId | undefined }
export const changes = (role: Role): boolean => role === 'editor' || role === 'owner'
const shownTo = (doc: DocReader, role: Role, cut?: PictureCutter, title?: string): Doc => shownDoc(doc, role === 'commenter' ? doc.margin.comments : [], cut, title)
export const readerFor = (doc: DocReader, role: Role): DocReader => (changes(role) || hidesNothing(doc) ? doc : shownTo(doc, role))
export const snapshotFor = (doc: DocReader, role: Role, cut?: PictureCutter, title?: string): Uint8Array => saveSnapshot(changes(role) ? doc : shownTo(doc, role, cut, title))

export function copy(doc: DocReader, { role, from, cut, title }: CopyOf): Uint8Array {
  if (!changes(role)) return saveSnapshot(shownDoc(doc, [], cut, title))
  const { links, sources, comments } = doc.margin, originals = new Map(doc.paths.flatMap((path) => { const bytes = doc.original(path); return bytes === undefined ? [] : [[path, bytes] as const] }))
  const parts = new Map(doc.paths.flatMap((path): readonly (readonly [string, Part])[] => { const part = doc.part(path), tree = doc.tree(path); return part === undefined ? [] : [[path, tree === undefined ? part : { ...part, content: { kind: 'tree', tree } }]] }))
  return saveSnapshot(new Doc({ title: doc.title, savedTitle: doc.savedTitle, main: doc.main, parts, originals, margin: new Margin({ links, sources, comments: comments.map((c) => ({ ...c, from: c.from ?? from })) }) }))
}
export const guarded = (doc: DocReader): readonly Guarded[] => doc.margin.comments.map((c) => ({ place: doc.addressOf(c.at) ?? '', what: 'comment', role: 'commenter', from: c.from }))

const aboutComments: ReadonlySet<string> = new Set(['addComment', 'replyToComment', 'editComment', 'resolveComment', 'deleteComment'])
const Placed = z.looseObject({ at: UserText }), Cited = z.looseObject({ source: Source })
function marginFor(edit: StoredEdit, role: Role, after: DocReader): StoredEdit | 'open it again' | 'nothing' {
  const plain = (at: UserText): boolean => isPlainPlace(after, at)
  if (edit.edit === 'citeSource') { const its = Cited.safeParse(edit.recorded); return its.success && plain(its.data['source'].at) ? edit : 'open it again' }
  if (edit.edit === 'putMarginBack') {
    const its = MarginChange.safeParse(edit.recorded)
    if (!its.success) return 'open it again'
    const left = role === 'viewer' ? { ...its.data, comments: undefined } : its.data
    return [...left.comments ?? [], ...left.links ?? [], ...left.sources ?? []].every((x) => x.to === null || plain(x.to.at)) && (left.texts ?? []).length === 0 ? { ...edit, recorded: left } : 'open it again'
  }
  if (role === 'viewer') return 'nothing'
  const its = edit.edit === 'addComment' ? Placed.safeParse(edit.recorded) : undefined
  return its === undefined || (its.success && plain(its.data['at'])) ? edit : 'open it again'
}
const isOfComment = (step: Step): boolean => step.kind === 'anchor' && CommentId.safeParse(step.of).success
const inMargin: ReadonlySet<string> = new Set([...aboutComments, 'putMarginBack', 'citeSource', 'removeSource'])
export function changeFor(recorded: Recorded, role: Role, after: DocReader): Recorded | 'open it again' {
  if (changes(role)) return recorded
  const edits: StoredEdit[] = [], results = recorded.results === undefined ? undefined : SettledBlocks.safeParse(recorded.results)
  if (results !== undefined && (!results.success || results.data.shown !== 'to all')) return 'open it again'
  for (const edit of recorded.edits) {
    if (inMargin.has(edit.edit)) {
      const its = edit.edit === 'removeSource' ? edit : marginFor(edit, role, after)
      if (its === 'open it again') return its
      if (its !== 'nothing') edits.push(its)
      continue
    }
    const read = Steps.safeParse(edit.recorded)
    if (!read.success || read.data.shown !== 'to all') return 'open it again'
    edits.push(role === 'viewer' && read.data.steps.some(isOfComment) ? { ...edit, recorded: { ...read.data, steps: read.data.steps.filter((s) => !isOfComment(s)) } } : edit)
  }
  return frozen({ ...recorded, edits, undo: [], resultsBefore: undefined })
}
const By = z.looseObject({ by: z.string().regex(/^u_/) }), InSource = z.looseObject({ source: By })
const InSteps = z.looseObject({ steps: z.array(z.looseObject({ link: z.nullish(z.looseObject({ confirmedBy: z.string().optional() })), source: z.nullish(By) })) })
export const signedBy = (edits: readonly StoredEdit[]): readonly string[] => edits.flatMap(({ recorded }) => {
  const own = By.safeParse(recorded), source = InSource.safeParse(recorded), inside = InSteps.safeParse(recorded)
  return [...(own.success ? [own.data.by] : []), ...(source.success ? [source.data.source.by] : []), ...(inside.success ? inside.data.steps.flatMap((s) => [...(s.link?.confirmedBy === undefined ? [] : [s.link.confirmedBy]), ...(s.source?.by === undefined ? [] : [s.source.by])]) : []), ...chartSigners(recorded)]
})
