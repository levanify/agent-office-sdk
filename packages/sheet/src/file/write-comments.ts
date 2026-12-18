import { readXml, type Element } from '@office/ooxml'
import { isRefusal } from '@office/core'
import type { ChangedPackage } from './changed-package.ts'
import { holdsControls, notesOn, ourName, readShapes, writeNotes, writeShapes, type PlacedNote } from './notes.ts'
import type { OpenedFile } from './opened-file.ts'
import { contentTypes } from './part-kinds.data.ts'
import type { View } from './places.ts'
import { threadsOn, writePeople, writeThreads } from './threaded-comments.ts'
import type { CellNote } from './what-leaves.ts'
import { sameMeaning } from './write-sheet.ts'

const refs = (n: { readonly row: number; readonly column: number }): string => `${n.row}:${n.column}`
export function writeSheetComments(now: View, before: View, part: string, number: number, added: readonly CellNote[], file: OpenedFile | undefined, out: ChangedPackage): string | undefined {
  const threads = threadsOn(now), taken = new Set(threads.map(refs)), own = notesOn(now), notes: readonly PlacedNote[] = [...own.filter((n) => !taken.has(refs(n))), ...added.filter((n) => !taken.has(refs(n))).map((n) => ({ ...n, by: ourName, was: undefined }))]
  const known = out.relations(part), shapesId = (): string | undefined => known.find((r) => r.type.endsWith('/vmlDrawing') && vmlFor(out, r.target))?.id, one = (kind: string): string | undefined => file?.one(part, kind)
  if (sameMeaning([own.map((n) => ({ ...n, was: undefined })), threads], [notesOn(before).map((n) => ({ ...n, was: undefined })), threadsOn(before)]) && added.length === 0) return shapesId()
  const comments = one('comments'), shapes = one('vmlDrawing'), said = one('threadedComment'), tree = (path: string | undefined): Element | undefined => (path === undefined ? undefined : file?.tree(path))
  const old = shapes === undefined ? undefined : readShapes(out.text(shapes) ?? '<xml/>'), drawn = old === undefined || isRefusal(old) ? undefined : old
  const dropped = (kind: string): void => { out.keepRelations(part, (r) => !r.type.endsWith(`/${kind}`)) }
  if (threads.length === 0 && said !== undefined) dropped('threadedComment')
  if (notes.length + threads.length === 0) {
    if (comments !== undefined) dropped('comments')
    if (drawn !== undefined && holdsControls(drawn)) { out.write(shapes ?? '', writeShapes([], drawn, number)); return shapesId() }
    dropped('vmlDrawing')
    return undefined
  }
  const commentsPart = comments ?? out.freePath('xl/comments#.xml'), shapesPart = shapes ?? out.freePath('xl/drawings/vmlDrawing#.vml')
  out.write(commentsPart, writeNotes(notes, threads, tree(comments), now.book.theme), contentTypes.comments)
  out.write(shapesPart, writeShapes([...notes.map((n) => ({ row: n.row, column: n.column, was: n.was })), ...threads.map((t) => ({ row: t.row, column: t.column, was: t.was }))], drawn, number), contentTypes.vmlDrawing)
  out.relate(part, 'comments', commentsPart)
  if (threads.length > 0) {
    const threadsPart = said ?? out.freePath('xl/threadedComments/threadedComment#.xml')
    out.write(threadsPart, writeThreads(threads, tree(said)), contentTypes.threadedComment)
    out.relate(part, 'threadedComment', threadsPart)
  }
  return out.relate(part, 'vmlDrawing', shapesPart)
}
const vmlFor = (out: ChangedPackage, path: string): boolean => /<x:ClientData/.test(out.text(path) ?? '')

export function writeEverybody(people: ReadonlyMap<string, string>, workbook: string, file: OpenedFile, out: ChangedPackage): void {
  const path = file.one(workbook, 'person'), text = path === undefined ? undefined : out.text(path), next = writePeople(text === undefined ? undefined : readXml(text), people)
  if (next === undefined) return
  const part = path ?? 'xl/persons/person.xml'
  out.write(part, next, contentTypes.person)
  out.relate(workbook, 'person', part)
}
