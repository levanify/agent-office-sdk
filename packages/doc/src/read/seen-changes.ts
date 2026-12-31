import { Result, Schema } from 'effect'
import { readAs, frozen, UserText, type Recorded, type StoredEdit } from '@office/core'
import { changeMargin, Margin, MarginChange } from '@office/draw'
import { elementsOf, type Element } from '@office/ooxml'
import type { ShownDoc } from '../file/shown-doc.ts'
import { readSpot } from '../model/address.ts'
import { applySteps, checkSteps } from '../model/apply-steps.ts'
import { base64 } from '../model/base64.ts'
import { Doc, type DocReader } from '../model/doc.ts'
import { PartPath, SlotKey, type BlockId } from '../model/ids.ts'
import type { Part } from '../model/parts.ts'
import { SettledBlocks } from '../model/reference-numbers.ts'
import { touchesOf } from '../model/step-touches.ts'
import { KeptBytes, keptBlocks, keptXml, keyOf, markOfTree, Steps, type Step } from '../model/steps.ts'
import { add, idOf, sameTree } from '../model/tree.ts'

const again = 'open it again'
export function partsOf(doc: DocReader): ReadonlyMap<string, Part> {
  return new Map(
    doc.paths.flatMap((path): readonly (readonly [string, Part])[] => {
      const part = doc.part(path),
        tree = doc.tree(path)
      return part === undefined
        ? []
        : [[path, tree === undefined ? part : { ...part, content: { kind: 'tree', tree } }]]
    }),
  )
}
export function beforeIt(
  after: DocReader,
  { undo, resultsBefore }: Pick<Recorded, 'undo' | 'resultsBefore'>,
): Doc | undefined {
  const { comments, links, sources } = after.margin,
    before = new Doc({
      title: after.title,
      savedTitle: after.savedTitle,
      main: after.main,
      parts: partsOf(after),
      originals: new Map(),
      margin: new Margin({ comments, links, sources }),
      memory: after.memory,
    }),
    results = resultsBefore === undefined ? undefined : readAs(SettledBlocks, resultsBefore)
  if (results !== undefined && Result.isFailure(results)) return undefined
  if (results !== undefined) before.putSettled(results.success)
  for (const { edit, recorded } of undo) {
    const margin = edit === 'putMarginBack' ? readAs(MarginChange, recorded) : undefined,
      steps = edit === 'putBack' ? readAs(Steps, recorded) : undefined
    if (margin !== undefined && Result.isSuccess(margin)) changeMargin(before, margin.success)
    else if (steps !== undefined && Result.isSuccess(steps) && checkSteps(before, steps.success) === undefined)
      applySteps(before, steps.success)
    else return undefined
  }
  return before
}

function staying(before: readonly BlockId[], after: readonly BlockId[]): ReadonlySet<BlockId> {
  const place = new Map(before.map((id, i) => [id, i])),
    ends: { readonly id: BlockId; readonly at: number; readonly under: number }[] = [],
    tops: number[] = [],
    stay = new Set<BlockId>()
  for (const id of after) {
    const at = place.get(id)
    if (at === undefined) continue
    let low = 0,
      high = tops.length
    while (low < high) {
      const middle = (low + high) >> 1
      if ((ends[tops[middle] ?? 0]?.at ?? 0) < at) low = middle + 1
      else high = middle
    }
    ends.push({ id, at, under: tops[low - 1] ?? -1 })
    tops[low] = ends.length - 1
  }
  for (let end = ends[tops.at(-1) ?? -1]; end !== undefined; end = ends[end.under]) stay.add(end.id)
  return stay
}
const named = (e: Element): boolean => idOf(e) !== undefined,
  idsOf = (all: readonly Element[]): readonly BlockId[] => all.flatMap((e) => idOf(e) ?? [])
const sameLook = (a: Element, b: Element): boolean =>
  a.name === b.name &&
  sameTree(
    { ...a, children: a.children.filter((c) => typeof c === 'string' || !named(c)) },
    { ...b, children: b.children.filter((c) => typeof c === 'string' || !named(c)) },
  )
function blocksCompared(inside: BlockId, before: Element, after: Element): readonly Step[] {
  const old = new Map(elementsOf(before).map((e) => [idOf(e), e])),
    now = elementsOf(after).filter(named),
    stay = staying(idsOf(elementsOf(before)), idsOf(now)),
    gone = [...old.keys()].flatMap((id) => (id === undefined || stay.has(id) ? [] : [id])),
    steps: Step[] = gone.length === 0 ? [] : [{ kind: 'take', ids: gone }]
  let last: BlockId | null = null,
    coming: Element[] = []
  const put = (): void => {
    if (coming.length > 0) steps.push({ kind: 'put', inside, after: last, xml: keptBlocks(coming) })
    last = idOf(coming.at(-1) ?? after) ?? last
    coming = []
  }
  for (const e of now) {
    const id = idOf(e),
      was = old.get(id)
    if (id === undefined || was === undefined || !stay.has(id)) {
      coming.push(e)
      continue
    }
    if (coming.length > 0) put()
    steps.push(...treeCompared(id, was, e))
    last = id
  }
  if (coming.length > 0) put()
  return steps
}
function treeCompared(id: BlockId, before: Element, after: Element): readonly Step[] {
  if (before === after || sameTree(before, after)) return []
  return before.name !== 'w:p' && elementsOf(after).some(named) && sameLook(before, after)
    ? blocksCompared(id, before, after)
    : [{ kind: 'instead', of: id, was: markOfTree(before), xml: keptXml(after) }]
}

const storedRelation = (r: Part['relations'][number]) => ({
  id: Schema.decodeUnknownSync(SlotKey)(r.id),
  type: Schema.decodeUnknownSync(UserText)(r.type),
  target: Schema.decodeUnknownSync(UserText)(r.target),
  external: r.external,
})
const whole = (path: string, { type, relations, content }: Part): Step => ({
  kind: 'part',
  path: Schema.decodeUnknownSync(PartPath)(path),
  part: {
    type: Schema.decodeUnknownSync(UserText)(type),
    relations: relations.map(storedRelation),
    ...(content.kind === 'bytes'
      ? { base64: Schema.decodeUnknownSync(KeptBytes)(base64(content.bytes)) }
      : { xml: keptXml(content.tree) }),
  },
})
const sameBytes = (a: Uint8Array, b: Uint8Array): boolean =>
  a === b || (a.length === b.length && a.every((x, i) => x === b[i]))
function slotsCompared(path: PartPath, before: Element, after: Element): readonly Step[] | undefined {
  const old = new Map(elementsOf(before).map((e) => [keyOf(e), e])),
    now = new Map(elementsOf(after).map((e) => [keyOf(e), e])),
    steps: Step[] = []
  if (old.size !== before.children.length || now.size !== after.children.length) return undefined
  let made = before
  for (const [key, e] of old)
    if (!now.has(key)) {
      steps.push({ kind: 'slot', path, key, xml: null })
      made = { ...made, children: made.children.filter((c) => c !== e) }
    }
  for (const [key, e] of now) {
    const was = old.get(key)
    if (was !== undefined && sameTree(was, e)) continue
    steps.push({ kind: 'slot', path, key, xml: keptXml(e) })
    made = was === undefined ? add(made, e) : { ...made, children: made.children.map((c) => (c === was ? e : c)) }
  }
  return sameTree(made, after) ? steps : undefined
}
interface Steplist {
  readonly first: readonly Step[]
  readonly blocks: readonly Step[]
  readonly last: readonly Step[]
}
function partCompared(
  path: PartPath,
  one: Part | undefined,
  two: Part | undefined,
  before: DocReader,
  after: DocReader,
): Steplist | typeof again {
  if (two === undefined) return { first: [], blocks: [], last: [{ kind: 'part', path, part: null }] }
  if (one === undefined) return { first: [whole(path, two)], blocks: [], last: [] }
  const ids = new Map(two.relations.map((r) => [r.id, r])),
    had = new Map(one.relations.map((r) => [r.id, r])),
    gone = one.relations.filter((r) => !ids.has(r.id)),
    relations = two.relations.filter(
      (r) =>
        JSON.stringify(storedRelation(r)) !==
        JSON.stringify(had.has(r.id) ? storedRelation(had.get(r.id) ?? r) : undefined),
    )
  const related = {
      first: relations.map((r): Step => ({
        kind: 'relation',
        path,
        id: Schema.decodeUnknownSync(SlotKey)(r.id),
        to: storedRelation(r),
      })),
      last: gone.map((r): Step => ({ kind: 'relation', path, id: Schema.decodeUnknownSync(SlotKey)(r.id), to: null })),
    },
    all = (): Steplist => ({ first: [whole(path, two)], blocks: [], last: [] })
  if (one.type !== two.type) return path === after.main ? again : all()
  if (one.content.kind === 'bytes' || two.content.kind === 'bytes')
    return one.content.kind === 'bytes' &&
      two.content.kind === 'bytes' &&
      sameBytes(one.content.bytes, two.content.bytes)
      ? { ...related, blocks: [] }
      : all()
  const story = before.story(path),
    now = after.story(path)
  if (story !== undefined && now !== undefined) {
    const old = before.tree(path),
      next = after.tree(path),
      hull = (tree: Element): Element => ({
        ...tree,
        children: tree.children.filter((c) => typeof c === 'string' || (c.name !== 'w:body' && !named(c))),
      })
    return story.id === now.id &&
      old !== undefined &&
      next !== undefined &&
      sameTree(hull(old), hull(next)) &&
      sameLook(story.container, now.container)
      ? { ...related, blocks: blocksCompared(story.id, story.container, now.container) }
      : path === after.main
        ? again
        : all()
  }
  const slots = one.content.tree === two.content.tree ? [] : slotsCompared(path, one.content.tree, two.content.tree)
  return slots === undefined ? all() : { first: [...related.first, ...slots], blocks: [], last: related.last }
}
function marginCompared(
  before: DocReader,
  after: DocReader,
  changed: ReadonlySet<BlockId>,
): { readonly steps: readonly Step[]; readonly comments: NonNullable<MarginChange['comments']> } {
  const isSame = (a: { readonly at: string }, b: { readonly at: string }): boolean => {
    const block = readSpot(b.at)?.block
    return (a === b || JSON.stringify(a) === JSON.stringify(b)) && (block === undefined || !changed.has(block))
  }
  const { links, sources, comments } = after.margin,
    was = before.margin,
    at = <T extends { readonly id: string }>(all: readonly T[]): ReadonlyMap<string, T> =>
      new Map(all.map((x) => [x.id, x])),
    [oldLinks, oldSources, oldComments, newLinks, newSources, newComments] = [
      at(was.links),
      at(was.sources),
      at(was.comments),
      at(links),
      at(sources),
      at(comments),
    ]
  const isNew =
    <T extends { readonly id: string; readonly at: string }>(old: ReadonlyMap<string, T>) =>
    (x: T): boolean => {
      const had = old.get(x.id)
      return had === undefined || !isSame(had, x)
    }
  return {
    steps: [
      ...was.links.filter((x) => !newLinks.has(x.id)).map(({ id }): Step => ({ kind: 'link', id, link: null })),
      ...was.sources.filter((x) => !newSources.has(x.id)).map(({ id }): Step => ({ kind: 'source', id, source: null })),
      ...links.filter(isNew(oldLinks)).map((link): Step => ({ kind: 'link', id: link.id, link })),
      ...sources.filter(isNew(oldSources)).map((source): Step => ({ kind: 'source', id: source.id, source })),
      ...comments
        .filter((x) => oldComments.has(x.id) && isNew(oldComments)(x))
        .map((x): Step => ({ kind: 'anchor', of: x.id, at: x.at })),
    ],
    comments: [
      ...was.comments.filter((x) => !newComments.has(x.id)).map(({ id }) => ({ id, to: null })),
      ...comments
        .filter((x) => {
          const had = oldComments.get(x.id)
          return had === undefined || JSON.stringify({ ...had, at: x.at }) !== JSON.stringify(x)
        })
        .map((x) => ({ id: x.id, to: x })),
    ],
  }
}
export function seenChanges(recorded: Recorded, before: ShownDoc, after: ShownDoc): Recorded | typeof again {
  const first: Step[] = [],
    blocks: Step[] = [],
    last: Step[] = []
  if (before.doc.main !== after.doc.main) return again
  for (const path of new Set([...before.doc.paths, ...after.doc.paths])) {
    const found = partCompared(
      Schema.decodeUnknownSync(PartPath)(path),
      before.doc.part(path),
      after.doc.part(path),
      before.doc,
      after.doc,
    )
    if (found === again) return again
    first.push(...found.first)
    blocks.push(...found.blocks)
    last.unshift(...found.last)
  }
  const steps: Step[] = [
    ...first.filter((s) => s.kind === 'part'),
    ...first.filter((s) => s.kind !== 'part'),
    ...blocks.filter((s) => s.kind === 'take'),
    ...blocks.filter((s) => s.kind !== 'take'),
    ...last.filter((s) => s.kind !== 'part'),
    ...last.filter((s) => s.kind === 'part'),
  ]
  if (before.doc.title !== after.doc.title)
    steps.push({ kind: 'title', title: Schema.decodeUnknownSync(UserText)(after.doc.title) })
  const changed = new Set(
      blocks.flatMap((s) =>
        s.kind === 'instead'
          ? [s.of]
          : s.kind === 'take'
            ? s.ids
            : s.kind === 'put'
              ? idsOf(elementsOf(after.doc.treeOf(s)))
              : [],
      ),
    ),
    margin = marginCompared(before.doc, after.doc, changed)
  steps.push(...margin.steps)
  if (after.uncut.size > 0) {
    const said = JSON.stringify(steps)
    if ([...after.uncut].some((name) => said.includes(name))) return again
  }
  const edits: readonly StoredEdit[] = [
    ...(steps.length === 0 ? [] : [{ edit: 'putBack', version: 1, recorded: { steps } }]),
    ...(margin.comments.length === 0
      ? []
      : [{ edit: 'putMarginBack', version: 1, recorded: { comments: margin.comments } }]),
  ]
  return frozen({
    ...recorded,
    edits,
    undo: [],
    touched: steps.length === 0 ? [] : touchesOf(before.doc, { steps }),
    results: undefined,
    resultsBefore: undefined,
  })
}
