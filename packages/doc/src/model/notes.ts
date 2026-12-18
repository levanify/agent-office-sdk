import { element, withChildren, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { BlockId, sharedName } from './ids.ts'
import { changeRuns } from './inline-tree.ts'
import type { Making } from './making.ts'
import { declared } from './parts.ts'
import type { Seat } from './targets.ts'
import { idOf, setting, withId } from './tree.ts'

export interface NoteSeat { readonly id: BlockId; readonly paragraph: Element; readonly from: number; readonly to: number; readonly number: number }
export function noteSeat(doc: DocReader, note: Element): NoteSeat | undefined {
  let number = 0
  for (const p of doc.paragraphs) if (doc.holds(p).notes) for (const piece of doc.inline(p).pieces) {
    if (piece.kind !== 'note' || piece.node.name !== 'w:footnoteReference') continue
    number++
    const id = idOf(p)
    if (piece.node.attributes['w:id'] === note.attributes['w:id'] && id !== undefined) return { id, paragraph: p, from: piece.from, to: piece.to, number }
  }
  return undefined
}
export const withoutNote = (p: Element, number: string): Element => changeRuns(p, (run) => {
  const left = run.children.filter((c) => typeof c === 'string' || c.name !== 'w:footnoteReference' || c.attributes['w:id'] !== number)
  return left.length === run.children.length ? [run] : left.every((c) => typeof c !== 'string' && c.name === 'w:rPr') ? [] : [withChildren(run, left)]
}).element
const own = (name: string): BlockId => BlockId.parse(`k_${sharedName(`footnotes ${name}`)}`)
const line = (id: string, type: string, sign: string): Element => withId(element('w:footnote', { 'w:type': type, 'w:id': id }, [
  withId(element('w:p', {}, [element('w:pPr', {}, [element('w:spacing', { 'w:after': 0, 'w:line': 240, 'w:lineRule': 'auto' })]), element('w:r', {}, [element(sign)])]), own(`${type} paragraph`)),
]), own(type))
export interface NotesSeat extends Seat { readonly path: string }
export function notesSeat(making: Making): NotesSeat {
  const path = making.doc.related('footnotes'), story = path === undefined ? undefined : making.doc.story(path), last = story?.blocks.at(-1)
  if (path !== undefined && story !== undefined) return { path, inside: story.id, after: last === undefined ? null : idOf(last) ?? null }
  const inside = own('all'), next = line('0', 'continuationSeparator', 'w:continuationSeparator')
  return { path: making.part('footnotes', () => withId(element('w:footnotes', declared('w', 'r'), [line('-1', 'separator', 'w:separator'), next]), inside)), inside, after: idOf(next) ?? null }
}
export const noteMark = (making: Making, node: Element): Element => element('w:r', {}, [element('w:rPr', {}, [setting('w:rStyle', making.standard('FootnoteReference'))]), node])
