import { OpenArtifact, type RawEdit, type Recorded } from '@office/core'
import { doc, type Doc, type DocReader } from '@office/doc'
import { contextFrom, did, settling, type OpenDocument } from './sample-document.ts'

export type Met = { readonly kind: 'clash' } | { readonly kind: 'refused'; readonly reason: string } | { readonly kind: 'both'; readonly file: OpenDocument; readonly second: Recorded }
export interface BothOrders { readonly one: Met; readonly other: Met }
export function after(start: Uint8Array, first: Recorded, second: Recorded): Met {
  const file = new OpenArtifact<DocReader, Doc>(doc, start)
  file.replay(first)
  if (file.clashes(second.touched, first.touched)) return { kind: 'clash' }
  const result = file.accept(second.edits, settling)
  return 'refusal' in result ? { kind: 'refused', reason: result.refusal.refused } : { kind: 'both', file, second: result }
}
export function bothOrders(start: Uint8Array, first: readonly RawEdit[], second: readonly RawEdit[]): BothOrders {
  const a = did(new OpenArtifact<DocReader, Doc>(doc, start), first, contextFrom('a')), b = did(new OpenArtifact<DocReader, Doc>(doc, start), second, contextFrom('b'))
  return { one: after(start, a, b), other: after(start, b, a) }
}
export const inBothOrders = (...asked: Parameters<typeof bothOrders>): readonly [Met, Met] => { const { one, other } = bothOrders(...asked); return [one, other] }
export type UndoneEarlier = { readonly kind: 'refused'; readonly reason: string } | { readonly kind: 'undone'; readonly file: OpenDocument }
export function undoneAfter(start: Uint8Array, first: readonly RawEdit[], second: readonly RawEdit[]): UndoneEarlier {
  const file = new OpenArtifact<DocReader, Doc>(doc, start), context = contextFrom('a'), early = did(file, first, context), late = did(file, second, context)
  const mine = file.clashes(early.touched, late.touched) ? undefined : file.accept(early.undo, settling, {}, 'undo')
  if (mine === undefined) return { kind: 'refused', reason: 'changed_since' }
  return 'refusal' in mine ? { kind: 'refused', reason: mine.refusal.refused } : { kind: 'undone', file }
}
export const startWith = (edits: readonly RawEdit[]): Uint8Array => { const file = new OpenArtifact<DocReader, Doc>(doc, doc.empty('Start')); for (const [i, edit] of edits.entries()) did(file, [edit], contextFrom(`s${i}x`)); return file.save() }
export const linesOf = (file: Pick<OpenDocument, 'reader'>): readonly string[] => file.reader.blocks.map((b) => (b.kind === 'paragraph' ? file.reader.inline(b.element).text : '[table]'))
