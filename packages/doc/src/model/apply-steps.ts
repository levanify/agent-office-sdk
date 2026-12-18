import { placeFrom, refuse, some, type NonEmpty, type Refusal, type Touch } from '@office/core'
import { elementsOf } from '@office/ooxml'
import { chartStepTouches, whyNotChartStep } from '@office/draw'
import { fromBase64 } from './base64.ts'
import { chartsRead } from './charts.ts'
import type { Doc, DocReader } from './doc.ts'
import type { BlockId } from './ids.ts'
import type { Part } from './parts.ts'
import { afterNow } from './neighbours.ts'
import { gapPlace, holderOf, partPlace, slotPlace, titlePlace } from './places.ts'
import { shownToAll } from './shown-to-all.ts'
import { RestingBlocks } from './resting-blocks.ts'
import { markOfTree, readKept, type Step, type Steps } from './steps.ts'
import { idsIn } from './story.ts'
import { idOf } from './tree.ts'
import { staysUsed } from './users-left.ts'
import { namesIn } from './users.ts'

type Placing = Extract<Step, { readonly kind: 'put' | 'move' }>
const partOf = (kept: Exclude<Extract<Step, { readonly kind: 'part' }>['part'], null>): Part => ({ type: kept.type, relations: kept.relations, content: kept.xml === undefined ? { kind: 'bytes', bytes: fromBase64(kept.base64 ?? '') } : { kind: 'tree', tree: readKept(kept.xml) } })
function seatNow(doc: DocReader, step: Placing): BlockId | null {
  const after = afterNow(doc, step)
  if (after === undefined) throw new Error('The place for this is no longer there')
  return after
}
function applyOne(doc: Doc, step: Step): void {
  switch (step.kind) {
    case 'instead': doc.rewrite(step.of, doc.treeOf(step)); return
    case 'take': doc.take(step.ids); return
    case 'put': doc.put(step.inside, seatNow(doc, step), elementsOf(doc.treeOf(step))); return
    case 'move': doc.move(step.ids, step.inside, seatNow(doc, step)); return
    case 'part': doc.putPart(step.path, step.part === null ? undefined : partOf(step.part), step.shared); return
    case 'relation': doc.relate(step.path, step.id, step.to ?? undefined, step.shared); return
    case 'slot': doc.putSlot(step.path, step.key, step.xml === null ? undefined : readKept(step.xml), step.shared); return
    case 'link': doc.putLink(step.id, step.link ?? undefined); return
    case 'source': doc.putSource(step.id, step.source ?? undefined); return
    case 'anchor': doc.putAnchor(step); return
    case 'carry': doc.carry(step); return
    case 'title': doc.rename(step.title); return
    case 'chart': doc.followChart(step.step); return
  }
}
export function applySteps(doc: Doc, { steps }: Steps): Steps {
  const back = doc.record(() => { for (const step of [...steps.filter((s) => s.kind === 'carry'), ...steps.filter((s) => s.kind !== 'carry')]) applyOne(doc, step) }, (did) => { for (const step of did) applyOne(doc, step) })
  return { steps: back, ...(shownToAll(doc, back) ? { shown: 'to all' } : {}) }
}

export type StepRefusal = Refusal<'deleted' | 'changed_since'>
export function checkSteps(doc: DocReader, { steps }: Steps): StepRefusal | undefined {
  const made = new Set<string>(), gone = new Set<string>(), parts = new Set<string>(), resting = new RestingBlocks(doc), brought = new Set(steps.flatMap((s) => (s.kind === 'part' && s.part !== null ? [String(s.path)] : [])))
  const there = (id: BlockId): boolean => made.has(id) || (!gone.has(id) && doc.storyOf(id) !== undefined)
  const seat = (step: Placing): BlockId | null | undefined => (!there(step.inside) ? undefined : step.after === null || there(step.after) ? step.after : gone.has(step.after) ? undefined : afterNow(doc, step))
  for (const step of steps) {
    if (step.kind === 'instead') {
      if (!there(step.of)) return refuse('deleted', 'That part of the document is no longer there')
      const now = made.has(step.of) ? undefined : doc.find(step.of), next = doc.treeOf(step)
      if (now !== undefined && markOfTree(now) !== step.was) return refuse('changed_since', 'That part of the document has changed since. Read it again')
      const stays = new Set<string>(idsIn(next))
      for (const id of now === undefined ? [] : idsIn(now)) if (!stays.has(id)) gone.add(id)
      for (const id of stays) { made.add(id); gone.delete(id) }
    } else if (step.kind === 'take') {
      for (const id of step.ids) {
        if (!there(id)) return refuse('deleted', 'That part of the document is no longer there')
        const now = doc.find(id)
        for (const inner of now === undefined ? [id] : idsIn(now)) { gone.add(inner); made.delete(inner) }
      }
      resting.take(step.ids)
    } else if (step.kind === 'put') {
      const after = seat(step)
      if (after === undefined) return refuse('deleted', 'The place for this is no longer there')
      const blocks = elementsOf(doc.treeOf(step))
      for (const block of blocks) for (const id of idsIn(block)) { made.add(id); gone.delete(id) }
      resting.put(step.inside, after, blocks)
    } else if (step.kind === 'move') {
      if (step.ids.some((id) => !there(id))) return refuse('deleted', 'That part of the document is no longer there')
      const after = seat(step)
      if (after === undefined) return refuse('deleted', 'The place for this is no longer there')
      const moving = new Set<string>(step.ids)
      if ((doc.storyOf(step.inside)?.pathTo(step.inside) ?? []).some((e) => moving.has(idOf(e) ?? ''))) return refuse('changed_since', 'That place has moved since. Read it again')
      resting.put(step.inside, after, resting.take(step.ids))
    } else if (step.kind === 'part') {
      if (step.part === null) parts.delete(step.path); else parts.add(step.path)
      if (step.part?.xml !== undefined) for (const id of idsIn(readKept(step.part.xml))) made.add(id)
    } else if (step.kind === 'chart') {
      const why = whyNotChartStep(chartsRead(doc), step.step)
      if (why !== undefined) return refuse(why.refused === 'deleted' ? 'deleted' : 'changed_since', why.message)
    } else if ((step.kind === 'slot' || step.kind === 'relation') && !parts.has(step.path) && doc.part(step.path) === undefined) return refuse('deleted', 'That part of the file is no longer there')
    if (step.kind === 'relation' && step.to?.external === false && !brought.has(step.to.target) && doc.part(step.to.target) === undefined) return refuse('deleted', 'The picture or the part of the file that this needs is no longer there')
  }
  return resting.emptied((id) => !gone.has(id))
}

function intoGap(doc: DocReader, step: Placing, made: ReadonlySet<string>): readonly Touch[] {
  const { inside } = step, after = step.after !== null && made.has(step.after) ? step.after : afterNow(doc, step) ?? step.after, story = doc.storyOf(inside), joins: readonly Touch[] = story === undefined || story.container.name === 'w:footnotes' ? [] : [{ joins: gapPlace(inside, after) }]
  if (inside !== story?.id) return [{ uses: placeFrom(`${doc.placeOf(inside)}/order`), what: 'content' }, { uses: doc.placeOf(inside), what: 'existence' }, ...joins]
  const { blocks } = story, at = after === null ? -1 : blocks.findIndex((b) => idOf(b) === after), next = blocks[at + 1], nextId = next === undefined ? undefined : idOf(next)
  return [{ opens: [after === null || made.has(after) ? 'start' : doc.placeOf(after), nextId === undefined ? 'end' : doc.placeOf(nextId)] }, ...joins]
}
function touchesOfOne(doc: DocReader, step: Step, made: ReadonlySet<string>): readonly Touch[] {
  switch (step.kind) {
    case 'instead': return made.has(step.of) ? [] : [{ writes: doc.placeOf(step.of), what: 'content' }]
    case 'take': return step.ids.filter((id) => !made.has(id)).map((id) => ({ writes: doc.placeOf(id), what: 'existence' }))
    case 'move': return [
      ...step.ids.filter((id) => !made.has(id)).flatMap((id): readonly Touch[] => [{ writes: doc.placeOf(id), what: 'format' }, { joins: gapPlace(holderOf(doc, id), id) }]),
      ...(made.has(step.inside) ? [] : intoGap(doc, step, made)),
    ]
    case 'put': return made.has(step.inside) ? [] : intoGap(doc, step, made)
    case 'slot': {
      const place = slotPlace(step.path, step.key)
      return [step.xml === null ? { writes: place, what: 'existence' } : step.shared === undefined ? { writes: place, what: 'content' } : { uses: place, what: 'content' }]
    }
    case 'link': case 'source': return [{ writes: placeFrom(step.id), what: 'content' }]
    case 'anchor': case 'carry': return []
    case 'title': return [{ writes: titlePlace(), what: 'content' }]
    case 'chart': return chartStepTouches(chartsRead(doc), step.step)
    case 'part': return step.part === null ? [{ writes: partPlace(step.path), what: 'existence' }] : []
    case 'relation': return step.to === null || step.to.external || step.shared === undefined ? [] : [{ uses: partPlace(step.to.target), what: 'existence' }]
  }
}
function namesNeeded(doc: DocReader, step: Step): readonly Touch[] {
  if (step.kind !== 'instead' && step.kind !== 'put') return []
  const now = step.kind === 'instead' ? doc.find(step.of) : undefined, had = now === undefined ? undefined : namesIn([now]), numbering = doc.related('numbering'), styles = doc.related('styles')
  return [...namesIn(step.kind === 'instead' ? [doc.treeOf(step)] : elementsOf(doc.treeOf(step))).keys()].flatMap((key): readonly Touch[] => {
    const path = key.startsWith('w:style/') ? styles : key.startsWith('w:num/') ? numbering : undefined
    return path === undefined || had?.has(key) === true ? [] : [{ uses: slotPlace(path, key), what: 'existence' }]
  })
}
export function touchesOf(doc: DocReader, { steps }: Steps): NonEmpty<Touch> {
  const made = new Set(steps.flatMap((s) => (s.kind === 'put' ? elementsOf(doc.treeOf(s)).flatMap(idsIn) : s.kind === 'part' && s.part?.xml !== undefined ? idsIn(readKept(s.part.xml)) : [])).filter((id) => doc.storyOf(id) === undefined))
  const stays = staysUsed(doc, steps), touches = new Map(steps.filter((s) => !stays(s)).flatMap((s) => [...touchesOfOne(doc, s, made), ...namesNeeded(doc, s)]).map((t) => [JSON.stringify(t), t]))
  return some([...touches.values()]) ?? [{ uses: titlePlace(), what: 'existence' }]
}
