import { placeFrom, refuse, some, type NonEmpty, type Refusal, type Touch } from '@office/core'
import { chartStepTouches, whyNotChartStep } from '@office/draw'
import { fromBase64 } from './base64.ts'
import { chartsRead } from './charts.ts'
import type { Doc, DocReader } from './doc.ts'
import { readBlockId, type BlockId } from './ids.ts'
import type { Part } from './parts.ts'
import { stylePlace, titlePlace } from './places.ts'
import { shownToAll } from './shown-to-all.ts'
import { markOfTree, readBlocks, readKept, type Step, type Steps } from './steps.ts'
import { idsIn } from './story.ts'
import { idOf } from './tree.ts'

const partOf = (kept: Exclude<Extract<Step, { readonly kind: 'part' }>['part'], null>): Part => ({ type: kept.type, relations: kept.relations, content: kept.xml === undefined ? { kind: 'bytes', bytes: fromBase64(kept.base64 ?? '') } : { kind: 'tree', tree: readKept(kept.xml) } })
function applyOne(doc: Doc, step: Step): void {
  switch (step.kind) {
    case 'instead': doc.change(step.of, () => readKept(step.xml)); return
    case 'take': doc.take(step.ids); return
    case 'put': doc.put(step.inside, step.after, readBlocks(step.xml)); return
    case 'part': doc.putPart(step.path, step.part === null ? undefined : partOf(step.part)); return
    case 'relation': doc.relate(step.path, step.id, step.to ?? undefined); return
    case 'slot': doc.putSlot(step.path, step.key, step.xml === null ? undefined : readKept(step.xml)); return
    case 'link': doc.putLink(step.id, step.link ?? undefined); return
    case 'source': doc.putSource(step.id, step.source ?? undefined); return
    case 'title': doc.rename(step.title); return
    case 'chart': doc.followChart(step.step); return
  }
}
export function applySteps(doc: Doc, { steps }: Steps): Steps {
  const back = doc.record(() => { for (const step of steps) applyOne(doc, step) })
  return { steps: back, ...(shownToAll(doc, back) ? { shown: 'to all' } : {}) }
}

export type StepRefusal = Refusal<'deleted' | 'changed_since'>
export function checkSteps(doc: DocReader, { steps }: Steps): StepRefusal | undefined {
  const made = new Set<string>(), gone = new Set<string>(), parts = new Set<string>()
  const there = (id: BlockId): boolean => made.has(id) || (!gone.has(id) && doc.storyOf(id) !== undefined)
  for (const step of steps) {
    if (step.kind === 'instead') {
      if (!there(step.of)) return refuse('deleted', 'That part of the document is no longer there')
      const now = made.has(step.of) ? undefined : doc.find(step.of), next = readKept(step.xml)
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
    } else if (step.kind === 'put') {
      if (!there(step.inside) || (step.after !== null && !there(step.after))) return refuse('deleted', 'The place for this is no longer there')
      for (const block of readBlocks(step.xml)) for (const id of idsIn(block)) { made.add(id); gone.delete(id) }
    } else if (step.kind === 'part') {
      if (step.part === null) parts.delete(step.path); else parts.add(step.path)
      if (step.part?.xml !== undefined) for (const id of idsIn(readKept(step.part.xml))) made.add(id)
    } else if (step.kind === 'chart') {
      const why = whyNotChartStep(chartsRead(doc), step.step)
      if (why !== undefined) return refuse(why.refused === 'deleted' ? 'deleted' : 'changed_since', why.message)
    } else if ((step.kind === 'slot' || step.kind === 'relation') && !parts.has(step.path) && doc.part(step.path) === undefined) return refuse('deleted', 'That part of the file is no longer there')
  }
  return undefined
}

function touchesOfOne(doc: DocReader, step: Step, made: ReadonlySet<string>): readonly Touch[] {
  switch (step.kind) {
    case 'instead': return made.has(step.of) ? [] : [{ writes: doc.placeOf(step.of), what: 'content' }]
    case 'take': return step.ids.filter((id) => !made.has(id)).map((id) => ({ writes: doc.placeOf(id), what: 'existence' }))
    case 'put': {
      if (made.has(step.inside)) return []
      if (step.inside !== doc.storyOf(step.inside)?.id) return [{ writes: placeFrom(`${doc.placeOf(step.inside)}/order`), what: 'content' }, { uses: doc.placeOf(step.inside), what: 'existence' }]
      const tops = doc.storyOf(step.inside)?.blocks ?? [], at = step.after === null ? -1 : tops.findIndex((b) => idOf(b) === step.after), next = tops[at + 1], nextId = next === undefined ? undefined : readBlockId(idOf(next))
      return [{ opens: [step.after === null || made.has(step.after) ? 'start' : doc.placeOf(step.after), nextId === undefined ? 'end' : doc.placeOf(nextId)] }]
    }
    case 'slot': return [{ writes: step.key.startsWith('w:style/') ? stylePlace(step.key.slice(8)) : placeFrom(`part/${step.path}/${step.key}`), what: 'content' }]
    case 'link': case 'source': return [{ writes: placeFrom(step.id), what: 'content' }]
    case 'title': return [{ writes: titlePlace(), what: 'content' }]
    case 'chart': return chartStepTouches(chartsRead(doc), step.step)
    case 'part': case 'relation': return []
  }
}
export function touchesOf(doc: DocReader, { steps }: Steps): NonEmpty<Touch> {
  const made = new Set(steps.flatMap((s) => (s.kind === 'put' ? readBlocks(s.xml).flatMap(idsIn) : s.kind === 'part' && s.part?.xml !== undefined ? idsIn(readKept(s.part.xml)) : [])))
  const touches = new Map(steps.flatMap((s) => touchesOfOne(doc, s, made)).map((t) => [JSON.stringify(t), t]))
  return some([...touches.values()]) ?? [{ uses: titlePlace(), what: 'existence' }]
}
