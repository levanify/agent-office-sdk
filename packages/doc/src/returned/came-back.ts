import { Result, Schema } from 'effect'
import {
  readAs,
  defineType,
  isRefusal,
  OpenArtifact,
  PersonId,
  refuse,
  UserText,
  type CameBack,
  type Context,
  type Refusal,
  type Returning,
  type StoredEdit,
} from '@office/core'
import { BrokenXml, everyElement, NotAnOfficeFile, type Element } from '@office/ooxml'
import { emptyDocument } from '../file/empty-document.ts'
import { readDocument } from '../file/read-document.ts'
import { readSpot } from '../model/address.ts'
import type { Doc, DocReader } from '../model/doc.ts'
import { noLayers } from '../model/formatting.ts'
import type { BlockId } from '../model/ids.ts'
import { Making } from '../model/making.ts'
import { Steps, type Step } from '../model/steps.ts'
import { fresh } from '../model/targets.ts'
import { idOf } from '../model/tree.ts'
import { deleteComment, editComment, putMarginBack, replyToComment, resolveComment } from '@office/draw'
import { addComment } from '../edits/margin/add-comment.ts'
import { putBack } from '../edits/undo/put-back.ts'
import { openSnapshot, saveSnapshot } from '../file/snapshot.ts'
import { overlapping } from '../model/places.ts'
import { nameByPerson } from './carried.ts'
import { commentEdits } from './comment-edits.ts'
import type { Anchored, Comparison, Plan, Planned } from './comparison.ts'
import { containerPlans, matchingOf } from './container-plans.ts'
import { crossed } from './crossing.ts'
import { definitionPlans } from './definition-plans.ts'
import { Findings, type Ask } from './findings.ts'
import { givenPlaces } from './given-places.ts'
import type { Matching } from './matched-blocks.ts'
import { edgesOf, sectionPairs, sectionPlans } from './section-plans.ts'
import { settingNotes } from './setting-notes.ts'
import { blocksOfPairs, vocabularyOf } from './vocabulary.ts'

const taking = defineType<DocReader, Doc>()({
  name: 'document',
  inverses: [putBack, putMarginBack],
  edits: [addComment, replyToComment, editComment, resolveComment, deleteComment],
  empty: (title) => saveSnapshot(emptyDocument(title)),
  open: openSnapshot,
  save: saveSnapshot,
  overlaps: overlapping,
  settle: (state) => state.settle(),
  putResults: () => undefined,
})
function opened(bytes: Uint8Array, name: string): Doc | Refusal {
  try {
    return readDocument(bytes, name.replace(/\.[^.]+$/, '')).doc
  } catch (problem) {
    if (problem instanceof NotAnOfficeFile) return refuse('invalid', problem.message)
    if (problem instanceof BrokenXml)
      return refuse('invalid', `${name} is damaged, so we cannot read it. ${problem.message}`)
    throw problem
  }
}
export function cameBack({
  mine: snapshot,
  gave: given,
  came: returned,
  name,
  now,
  ids,
  who,
}: Returning): CameBack | Refusal {
  const gave = opened(given, name),
    came = opened(returned, name)
  if (isRefusal(gave)) return gave
  if (isRefusal(came)) return came
  const mine = openSnapshot(snapshot),
    { cmp, plans, found } = comparisonOf({ mine, gave, came, ids }),
    scratch = new OpenArtifact<DocReader, Doc>(taking, snapshot),
    run = new Running(cmp, scratch, {
      ids,
      author: Schema.decodeUnknownSync(PersonId)('u_office'),
      authorName: Schema.decodeUnknownSync(UserText)('Office'),
      now,
      linked: () => undefined,
      upload: () => undefined,
    })
  run.all(plans)
  for (const edit of commentEdits(cmp, scratch.reader, who)) run.edit(edit)
  return { edits: onlyUsed(run.edits, cmp), asks: found.asks, twins: found.twins, notes: found.notes }
}
function onlyUsed(edits: readonly StoredEdit[], { words }: Comparison): readonly StoredEdit[] {
  const [first, ...rest] = edits,
    made = first?.edit === 'putBack' ? Result.getOrUndefined(readAs(Steps, first.recorded)) : undefined,
    ids = new Map<string, string>([
      ...words.newStyles.map((s) => [`w:style/${words.styles.get(s.id) ?? ''}`, words.styles.get(s.id) ?? ''] as const),
      ...words.newLists.map((l) => [`w:num/${words.lists.get(l) ?? ''}`, words.lists.get(l) ?? ''] as const),
    ])
  if (first === undefined || made === undefined || ids.size === 0) return edits
  const told = JSON.stringify(rest),
    kept = new Set<Step>(),
    keptText: string[] = [],
    slots = [...made.steps].reverse(),
    says = (text: string, id: string): boolean => text.includes(`"${id}\\"`) || text.includes(`"${id}"`)
  for (let before = -1; before !== kept.size;) {
    before = kept.size
    for (const step of slots)
      if (step.kind === 'slot' && !kept.has(step)) {
        const id = ids.get(step.key) ?? step.key.slice(step.key.indexOf('/') + 1)
        if ((ids.has(step.key) && says(told, id)) || keptText.some((text) => says(text, id))) {
          kept.add(step)
          keptText.push(step.xml ?? '')
        }
      }
  }
  const needed = kept.size > 0 || made.steps.some((s) => s.kind === 'part' && told.includes(s.path)),
    steps = made.steps.filter((s) => kept.has(s) || (s.kind !== 'slot' && needed))
  return steps.length === 0
    ? rest
    : [{ ...first, recorded: Schema.decodeUnknownSync(Steps)({ ...made, steps }) }, ...rest]
}

function batches(parts: readonly Planned[]): readonly (readonly Planned[])[] {
  const out: Planned[][] = []
  for (const [i, part] of parts.entries())
    if (i === 0 || part.apart === true || parts[i - 1]?.apart === true) out.push([part])
    else out.at(-1)?.push(part)
  return out
}
const atOnce = 200
interface PlanMade {
  readonly stored: Steps
  readonly asks: readonly Ask[]
  readonly comments: readonly Anchored[]
}
class Running {
  readonly #cmp: Comparison
  readonly #file: OpenArtifact<DocReader, Doc>
  readonly #context: Context
  readonly #edits: StoredEdit[] = []
  constructor(cmp: Comparison, file: OpenArtifact<DocReader, Doc>, context: Context) {
    this.#cmp = cmp
    this.#file = file
    this.#context = context
  }
  get edits(): readonly StoredEdit[] {
    return this.#edits
  }
  readonly edit = (edit: StoredEdit): boolean => {
    const did = this.#try([edit])
    if (did) this.#edits.push(edit)
    return did
  }
  #try(edits: readonly StoredEdit[], aloud = true): boolean {
    const done = this.#file.accept(edits, undefined, {}, 'undo')
    if (!('refusal' in done)) return true
    if (!aloud) return false
    this.#cmp.say(`A change from Office was not taken over. ${done.refusal.message}`)
    return false
  }
  readonly all = (plans: readonly Plan[]): void => {
    let group: { readonly plan: Plan; readonly made: PlanMade }[] = []
    const flush = (): void => {
      const these = group,
        steps = these.flatMap((x) => x.made.stored.steps)
      group = []
      if (steps.length === 0) return
      if (!this.#try([{ edit: 'putBack', version: 1, recorded: Schema.decodeUnknownSync(Steps)({ steps }) }], false)) {
        for (const { plan } of these) this.plan(plan)
        return
      }
      for (const { made } of these) {
        this.#edits.push({ edit: 'putBack', version: 1, recorded: made.stored })
        for (const ask of made.asks) this.#cmp.ask(ask)
      }
      this.#anchor(these.flatMap((x) => x.made.comments))
    }
    for (const plan of plans) {
      const made = 'parts' in plan || plan.inPlace !== true ? undefined : this.#made([plan])
      if (made?.stored.steps.every((s) => s.kind === 'instead') === true) {
        group.push({ plan, made })
        if (group.length >= atOnce) flush()
      } else {
        flush()
        this.plan(plan)
      }
    }
    flush()
  }
  readonly plan = (plan: Plan): void => {
    const steps: Step[] = [],
      comments: Anchored[] = []
    let shown = true
    for (const parts of 'parts' in plan ? batches(plan.parts) : [[plan]]) {
      const made = this.#made(parts)
      if (made.stored.steps.length === 0 || !this.#try([{ edit: 'putBack', version: 1, recorded: made.stored }]))
        continue
      steps.push(...made.stored.steps)
      comments.push(...made.comments)
      shown &&= made.stored.shown === 'to all'
      for (const ask of made.asks) this.#cmp.ask(ask)
    }
    if (steps.length > 0)
      this.#edits.push({
        edit: 'putBack',
        version: 1,
        recorded: Schema.decodeUnknownSync(Steps)({ steps, ...(shown ? { shown: 'to all' } : {}) }),
      })
    this.#anchor(comments)
  }
  #made(parts: readonly Planned[]): PlanMade {
    const making = new Making(this.#file.reader, this.#context, this.#file.reader.main),
      steps: Step[] = [],
      asks: Ask[] = [],
      comments: Anchored[] = []
    for (const part of parts) {
      const outcome = part.run(making, this.#file.reader)
      if (typeof outcome === 'string') {
        this.#cmp.say(outcome)
        continue
      }
      steps.push(...outcome.steps)
      asks.push(...outcome.asks)
      comments.push(...(outcome.comments ?? []))
    }
    return { stored: making.alsoInContents(steps), asks, comments }
  }
  #anchor(all: readonly Anchored[]): void {
    const comments = all.flatMap(({ id, at }) => {
      const own = this.#file.reader.margin.comments.find((c) => c.id === id)
      return own === undefined ? [] : [{ id: own.id, to: { ...own, at: Schema.decodeUnknownSync(UserText)(at) } }]
    })
    if (comments.length > 0) this.edit({ edit: 'putMarginBack', version: 1, recorded: { comments } })
  }
}

interface Comparing {
  readonly mine: Doc
  readonly gave: Doc
  readonly came: Doc
  readonly ids: Returning['ids']
}
function comparisonOf({ mine, gave, came, ids }: Comparing): {
  readonly cmp: Comparison
  readonly plans: readonly Plan[]
  readonly found: Findings
} {
  const body = { gave: gave.main, came: came.main },
    matching = matchingOf({ gave, came }, body, gave.body.container, came.body.container),
    next = (): string => fresh({ ids })
  const { mineOf, joined } = givenPlaces(mine, gave),
    met = new Map<BlockId, BlockId>()
  for (const m of matching.met)
    for (const [i, u] of m.gave.entries()) {
      const a = u.blocks.at(-1),
        b = (m.gave.length === 1 ? m.came.at(-1) : m.came[i])?.blocks.at(-1),
        from = a === undefined ? undefined : idOf(a),
        to = b === undefined ? undefined : idOf(b)
      if (from !== undefined && to !== undefined) met.set(from, to)
    }
  const sections = sectionPairs(gave, came, met),
    edges = edgesOf(gave, came, sections),
    stories = [...edges.paths].flatMap(([theirs, ours]) => {
      const g = gave.story(ours),
        c = came.story(theirs)
      return g === undefined || c === undefined
        ? []
        : [{ g, c, matching: matchingOf({ gave, came }, { gave: ours, came: theirs }, g.container, c.container) }]
    })
  const pairs = [matching, ...stories.map((s) => s.matching)].flatMap((m: Matching) =>
    blocksOfPairs(m.met.map((x) => [x.gave.flatMap((u) => u.blocks), x.came.flatMap((u) => u.blocks)] as const)),
  )
  const ownOf = (path: string): BlockId | undefined => mineOf.get(gave.story(path)?.id ?? gave.body.id),
    ownPath = (path: string): string => {
      const own = ownOf(path)
      return (own === undefined ? undefined : mine.storyOf(own)?.path) ?? path
    }
  const found = new Findings(mine, new Map([...edges.paths].map(([theirs, path]) => [theirs, ownPath(path)]))),
    cmp: Comparison = {
      mine,
      gave,
      came,
      ids,
      mineOf,
      joined,
      words: vocabularyOf({ mine, gave, came }, pairs, next),
      named: namesIn(mine),
      pointed: pointedIn(mine),
      say: found.say,
      ask: found.ask,
      twin: found.twin,
      met: found.met,
      seat: found.seat,
      seatOf: found.seatOf,
      edgeOf: found.edgeOf,
      edgeMade: found.edgeMade,
      notesOf: found.notesOf,
      look: found.look,
    }
  const inBody = containerPlans(
    cmp,
    { ...body, gaveInside: noLayers, cameInside: noLayers },
    gave.body.container,
    came.body.container,
    mine.body.id,
    matching,
  )
  const inEdges = stories.flatMap(({ g, c, matching: known }) => {
    const own = ownOf(g.path)
    return own === undefined
      ? []
      : containerPlans(
          cmp,
          { gave: g.path, came: c.path, gaveInside: noLayers, cameInside: noLayers },
          g.container,
          c.container,
          own,
          known,
        )
  })
  settingNotes(cmp)
  const inNotes = found.notePairs.flatMap(([g, c]) => notePlans(cmp, g, c))
  const plans = crossed(cmp, [
    ...definitionPlans(cmp),
    ...inBody,
    ...inEdges,
    ...sectionPlans(cmp, sections, edges),
    ...inNotes,
  ])
  return { cmp, plans, found }
}
function notePlans(cmp: Comparison, g: Element, c: Element): readonly Plan[] {
  const kind = g.name === 'w:footnoteReference' ? 'footnotes' : 'endnotes',
    ours = cmp.gave.related(kind),
    theirs = cmp.came.related(kind),
    noteIn = (file: DocReader, path: string | undefined, e: Element): Element | undefined =>
      path === undefined
        ? undefined
        : file.story(path)?.blocks.find((n) => n.attributes['w:id'] === e.attributes['w:id'])
  const a = noteIn(cmp.gave, ours, g),
    b = noteIn(cmp.came, theirs, c),
    id = a === undefined ? undefined : idOf(a),
    own = id === undefined ? undefined : cmp.mineOf.get(id)
  return a === undefined || b === undefined || own === undefined || ours === undefined || theirs === undefined
    ? []
    : containerPlans(cmp, { gave: ours, came: theirs, gaveInside: noLayers, cameInside: noLayers }, a, b, own)
}
function namesIn(mine: DocReader): ReadonlySet<string> {
  const out = new Set<string>()
  for (const story of mine.stories)
    for (const b of story.blocks)
      if (mine.holds(b).bookmarks || b.name !== 'w:p')
        for (const e of everyElement(b)) {
          const name = nameByPerson(e)
          if (name !== undefined) out.add(name)
        }
  return out
}
function pointedIn(mine: DocReader): ReadonlySet<BlockId> {
  const { comments, links, sources } = mine.margin,
    out = new Set<BlockId>()
  for (const { at } of [...comments, ...links, ...sources]) {
    const block = readSpot(at)?.block
    if (block !== undefined)
      for (const e of mine.storyOf(block)?.pathTo(block) ?? []) {
        const id = idOf(e)
        if (id !== undefined) out.add(id)
      }
  }
  return out
}
