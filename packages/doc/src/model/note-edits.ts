import { isRefusal, refuse, some } from '@office/core'
import { element, elementsOf } from '@office/ooxml'
import { linksReplaced } from './cited-again.ts'
import { paragraphsFor } from './content-blocks.ts'
import type { Words } from './content-input.ts'
import { paragraphsIn } from './flow.ts'
import { insertAt } from './inline-tree.ts'
import type { Making } from './making.ts'
import { noteMark, notesSeat, noteSeat, withoutNote, type NoteKind } from './notes.ts'
import { putAt } from './outside-revisions.ts'
import { insteadOf, keepsLinks, lostLinks, offsetAt, paragraphAt, putting, type FoundBlock } from './targets.ts'
import { cleanText, runOf } from './text-changes.ts'
import { rewritten, stepsBetween } from './text-steps.ts'
import { withId } from './tree.ts'

export function addNote(
  making: Making,
  kind: NoteKind,
  input: {
    readonly at: string
    readonly text: Words
    readonly offset?: number | undefined
    readonly behind?: string | { readonly find: string; readonly which: number } | undefined
  },
) {
  const doc = making.doc,
    at = paragraphAt(doc, input.at)
  if (isRefusal(at)) return at
  if (doc.storyOf(at.id)?.path !== doc.main)
    return refuse(
      'invalid',
      kind === 'footnote'
        ? 'A footnote cannot stand in another footnote, a header or a footer'
        : 'An endnote needs a body paragraph',
    )
  const offset = offsetAt(doc, at, input),
    seed = making.number()
  if (isRefusal(offset)) return offset
  const seat = notesSeat(making, kind)
  const used = new Set(doc.story(seat.path)?.blocks.map((block) => block.attributes['w:id']))
  let number = seed
  for (let i = 1; used.has(number); i++) number = seed + 'x' + i.toString(36)
  making.enter(seat.path)
  const inside = paragraphsFor(
    making,
    { paragraph: input.text },
    element('w:pPr', {}, [
      element('w:pStyle', { 'w:val': making.standard(kind === 'footnote' ? 'FootnoteText' : 'EndnoteText') }),
    ]),
  )
  if (isRefusal(inside)) return inside
  const [first, ...rest] = inside,
    mark = [noteMark(making, element('w:' + kind + 'Ref'), kind), runOf(' ', undefined)]
  if (first === undefined)
    return refuse('invalid', kind === 'footnote' ? 'A footnote needs text' : 'An endnote needs text')
  const note = withId(element('w:' + kind, { 'w:id': number }, [insertAt(first, 0, mark), ...rest]), making.block())
  return making.steps([
    putting(seat, [note]),
    ...insteadOf(doc, [
      putAt(at.element, offset, [noteMark(making, element('w:' + kind + 'Reference', { 'w:id': number }), kind)]),
    ]),
  ])
}
export function changeNote(
  making: Making,
  kind: NoteKind,
  at: FoundBlock,
  input: { readonly at: string; readonly text: string | null; readonly linksMayGo?: boolean | undefined },
) {
  const doc = making.doc
  const inside = at.element.name === 'w:' + kind ? some([...paragraphsIn(elementsOf(at.element))]) : undefined
  if (inside === undefined) return refuse('invalid', `${input.at} is not a ${kind}`)
  if (input.text === null) {
    const seat = noteSeat(doc, at.element),
      lost = lostLinks(doc, [at.element], [])
    return (
      keepsLinks(lost, input.linksMayGo) ??
      making.steps([
        ...(seat === undefined
          ? []
          : insteadOf(doc, [withoutNote(seat.paragraph, at.element.attributes['w:id'] ?? '', kind)])),
        { kind: 'take', ids: [at.id] },
        ...lost,
      ])
    )
  }
  const whole = inside.map((p) => doc.inline(p).text).join('\n'),
    from = /^[ \t]*/.exec(whole)?.[0].length ?? 0,
    after = rewritten(doc, inside, { from, to: whole.length }, cleanText(input.text), making.block),
    lost = linksReplaced(doc, { before: inside, after, linksMayGo: input.linksMayGo, later: making.context.later })
  return isRefusal(lost) ? lost : making.steps([...stepsBetween(doc, inside, after), ...lost])
}
