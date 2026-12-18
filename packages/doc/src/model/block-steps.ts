import { refuse } from '@office/core'
import { child, element, elementsOf, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { cutField } from './fields.ts'
import { paragraphsIn } from './flow.ts'
import type { BlockId } from './ids.ts'
import { idsIn } from './story.ts'
import { keptXml, markOfTree, type Step } from './steps.ts'
import { instead, putting, type FoundBlock, type Invalid, type Seat } from './targets.ts'
import { drop, idOf, put, withId, withProperties } from './tree.ts'

const wraps: ReadonlySet<string> = new Set(['w:sdt', 'w:sdtContent', 'w:customXml'])
const sectionIn = (p: Element): Element | undefined => child(child(p, 'w:pPr'), 'w:sectPr')
export const isEmptyParagraph = (p: Element): boolean => p.name === 'w:p' && elementsOf(p).every((c) => c.name === 'w:pPr' || c.name === 'w:proofErr')
export const bareParagraph = (id: BlockId, like?: Element): Element => {
  const settings = child(like, 'w:pPr'), kept = settings === undefined ? undefined : drop(settings, 'w:sectPr', 'w:pPrChange')
  return withId(element('w:p', {}, [kept === undefined || kept.children.length === 0 ? undefined : kept]), id)
}
export function wholeBlocks(doc: DocReader, blocks: readonly FoundBlock[]): readonly BlockId[] {
  const gone = new Set<string>(blocks.map((b) => b.id)), out = new Set<BlockId>()
  for (const { id } of blocks) {
    const path = doc.storyOf(id)?.pathTo(id) ?? []
    let top = id
    for (const e of path.slice(0, -1).reverse()) {
      const inside = elementsOf(e).filter((c) => c.name === 'w:p' || c.name === 'w:tbl' || c.name === 'w:sdtContent' || c.name === 'w:sdt')
      if (!wraps.has(e.name) || !inside.every((c) => gone.has(idOf(c) ?? ''))) break
      top = idOf(e) ?? top
      gone.add(top)
    }
    out.add(top)
  }
  return [...out].filter((id) => !(doc.storyOf(id)?.pathTo(id) ?? []).slice(0, -1).some((e) => out.has(idOf(e) ?? id) && idOf(e) !== id))
}
export function checkFields(doc: DocReader, blocks: readonly FoundBlock[]): Invalid | undefined {
  const gone = new Set<string>([...paragraphsIn(blocks.map((b) => b.element))].flatMap((p) => idOf(p) ?? [])), field = cutField(doc, gone)
  if (field === undefined) return undefined
  const first = doc.blocks.find((b) => b.id === field.paragraphs[0])?.number, last = doc.blocks.find((b) => b.id === field.paragraphs.at(-1))?.number
  return refuse('invalid', `That is a part of ${field.name === 'TOC' ? 'a table of contents' : 'a field'} that runs from paragraph ${first ?? '?'} to ${last ?? '?'}. Take all of it, or none`)
}
export function removing(doc: DocReader, blocks: readonly FoundBlock[], next: () => BlockId): readonly Step[] {
  const gone = new Set(wholeBlocks(doc, blocks)), steps: Step[] = [], taken: BlockId[] = []
  for (const id of gone) {
    const e = doc.find(id), path = doc.storyOf(id)?.pathTo(id) ?? [], section = e?.name === 'w:p' ? sectionIn(e) : undefined
    if (e !== undefined && section !== undefined && path.length === 1 && !isEmptyParagraph(e)) {
      const at = doc.blockAt(id) ?? 0, before = doc.blocks[at - 1]
      const step = before !== undefined && before.kind === 'paragraph' && !gone.has(before.id) && sectionIn(before.element) === undefined && doc.storyOf(before.id)?.pathTo(before.id).length === 1
        ? instead(doc, withProperties(before.element, 'w:pPr', (s) => put(s, section))) : undefined
      if (step === undefined) { steps.push({ kind: 'instead', of: id, was: markOfTree(e), xml: keptXml(withProperties(bareParagraph(next()), 'w:pPr', (s) => put(s, section))) }); continue }
      steps.push(step)
    }
    taken.push(id)
  }
  if (taken.length > 0) steps.push({ kind: 'take', ids: taken })
  return [...steps, ...fillers(doc, gone, next)]
}
function inOrder(doc: DocReader, ids: readonly BlockId[]): readonly BlockId[] {
  const order = new Map<BlockId, number>()
  for (const story of new Set(ids.flatMap((id) => doc.storyOf(id) ?? []))) for (const id of idsIn(story.container)) order.set(id, order.size)
  return [...ids].sort((a, b) => (order.get(a) ?? 0) - (order.get(b) ?? 0))
}
export function moving(doc: DocReader, blocks: readonly FoundBlock[], seat: Seat, next: () => BlockId): readonly Step[] {
  const whole = wholeBlocks(doc, blocks), within = whole.some((id) => (doc.storyOf(seat.inside)?.pathTo(seat.inside) ?? []).some((e) => idOf(e) === id)), going = inOrder(doc, within ? blocks.map((b) => b.id) : whole), gone = new Set(going), steps: Step[] = []
  const siblings = elementsOf(doc.find(seat.inside) ?? doc.body.container), before = siblings.slice(0, siblings.findIndex((e) => idOf(e) === seat.after) + 1), behind = before.findLast((e) => { const id = idOf(e); return id !== undefined && !gone.has(id) }), moved = new Map<BlockId, Element>()
  for (const id of going) {
    const e = doc.find(id), section = e?.name === 'w:p' ? sectionIn(e) : undefined
    if (e === undefined) continue
    moved.set(id, e)
    if (section === undefined || (isEmptyParagraph(e) && seat.inside === doc.body.id)) continue
    const bare = withProperties(e, 'w:pPr', (s) => drop(s, 'w:sectPr')), step = instead(doc, bare), home = doc.storyOf(id)?.pathTo(id).at(-2), at = doc.blockAt(id) ?? 0, above = doc.blocks[at - 1]
    const ends = home === undefined && above !== undefined && above.kind === 'paragraph' && !gone.has(above.id) && sectionIn(above.element) === undefined && doc.storyOf(above.id)?.pathTo(above.id).length === 1 ? instead(doc, withProperties(above.element, 'w:pPr', (s) => put(s, section))) : undefined
    steps.push(ends ?? putting({ inside: (home === undefined ? undefined : idOf(home)) ?? doc.body.id, after: id }, [withProperties(bareParagraph(next()), 'w:pPr', (s) => put(s, section))]), ...(step === undefined ? [] : [step]))
    moved.set(id, bare)
  }
  let after = behind === undefined ? null : idOf(behind) ?? null, run: readonly BlockId[] = []
  const flush = (): void => { if (run.length > 0) { steps.push({ kind: 'move', ids: run, inside: seat.inside, after }); after = run.at(-1) ?? after } run = [] }
  for (const e of separated(doc, { inside: seat.inside, after }, [...moved.values()], next, gone)) {
    const id = idOf(e)
    if (id === undefined) continue
    if (moved.has(id)) { run = [...run, id]; continue }
    flush()
    steps.push(putting({ inside: seat.inside, after }, [e]))
    after = id
  }
  flush()
  return [...steps, ...fillers(doc, gone, next, { inside: seat.inside, after: behind === undefined ? null : idOf(behind) ?? null })]
}
function fillers(doc: DocReader, gone: ReadonlySet<BlockId>, next: () => BlockId, to?: Seat): readonly Step[] {
  const steps: Step[] = [], seen = new Set<BlockId>()
  for (const id of gone) {
    const story = doc.storyOf(id), parent = story?.pathTo(id).at(-2) ?? story?.container, inside = story === undefined || parent === undefined ? undefined : idOf(parent) ?? story.id
    if (parent === undefined || inside === undefined || seen.has(inside) || wraps.has(parent.name)) continue
    seen.add(inside)
    const left = elementsOf(parent).filter((c) => /^w:(p|tbl|sdt|customXml)$/.test(c.name) && !gone.has(idOf(c) ?? id)), last = left.at(-1)
    if ((last !== undefined && last.name !== 'w:tbl') || (to?.inside === inside && (last === undefined || idOf(last) === to.after))) continue
    const seat: Seat = { inside, after: last === undefined ? null : idOf(last) ?? null }
    steps.push(putting(seat, [bareParagraph(next(), elementsOf(parent).findLast((c) => c.name === 'w:p'))]))
  }
  return steps
}
const blankLine = (doc: DocReader, seat: Seat): BlockId | undefined => {
  const [only, ...more] = doc.body.blocks.filter((b) => b.name !== 'w:sectPr')
  return seat.inside === doc.body.id && only !== undefined && more.length === 0 && isEmptyParagraph(only) && sectionIn(only) === undefined ? idOf(only) : undefined
}
export function placed(doc: DocReader, seat: Seat, blocks: readonly Element[], next: () => BlockId): readonly Step[] {
  const blank = blankLine(doc, seat)
  if (blank === undefined || blocks.length === 0) return [putting(seat, separated(doc, seat, blocks, next))]
  return [putting(seat, separated(doc, seat, blocks, next, new Set([blank]))), { kind: 'take', ids: [blank] }]
}
export function separated(doc: DocReader, seat: Seat, blocks: readonly Element[], next: () => BlockId, gone: ReadonlySet<string> = new Set()): readonly Element[] {
  const parent = doc.find(seat.inside), children = (parent === undefined ? [] : elementsOf(parent)).filter((c) => !gone.has(idOf(c) ?? '')), at = seat.after === null ? -1 : children.findIndex((c) => idOf(c) === seat.after)
  const before = children[at], behind = children.slice(at + 1).find((c) => c.name !== 'w:tcPr' && c.name !== 'w:bookmarkEnd'), out: Element[] = []
  for (const b of blocks) { if (b.name === 'w:tbl' && (out.at(-1) ?? before)?.name === 'w:tbl') out.push(bareParagraph(next())); out.push(b) }
  if (out.at(-1)?.name === 'w:tbl' && (behind === undefined || behind.name === 'w:tbl' || behind.name === 'w:sectPr')) out.push(bareParagraph(next()))
  return out
}
