import { Schema } from 'effect'
import { isRefusal, refuse, UserText, type CameBack, type Refusal, type Returning } from '@office/core'
import { BrokenXml, NotAnOfficeFile, type Element } from '@office/ooxml'
import { readDeck } from '../file/read-deck.ts'
import { openSnapshot } from '../file/snapshot.ts'
import type { Deck, DeckReader } from '../model/deck.ts'
import type { SlideId } from '../model/ids.ts'
import { everyShape, numberOfShape } from '../model/shape-tree.ts'
import { pathForSlide } from '../model/slide-copy.ts'
import type { SlideEntry } from '../model/slides.ts'
import { newSlideId } from '../model/targets.ts'
import { CameParts } from './came-parts.ts'
import { checkedPlaces } from './checked-places.ts'
import { FollowingMarks, marksOf } from './following-marks.ts'
import { matchLists } from './matched-lists.ts'
import { broughtOver, movedBetween, type Moved } from './moved-between-slides.ts'
import { inOurNames, pairedSlide, withoutRedrawn, type PairedSlide } from './paired-slides.ts'
import { redrawnShapes } from './redrawn-shapes.ts'
import { savedBy, type Program } from './saving-program.ts'
import { seenSlide, type SeenSlide } from './seen-slide.ts'
import { takenDesign, takenSettings } from './taken-design.ts'
import type { Upload } from './taken-shape.ts'
import { takenSlide } from './taken-slide.ts'
import { takenAway, takenOrder, takenSections, type SlideLists } from './taken-slides.ts'
import { TakingOver } from './taking-over.ts'

const sameBytes = (a: Uint8Array, b: Uint8Array): boolean => a.length === b.length && a.every((n, i) => n === b[i])
function opened(bytes: Uint8Array, name: string): Deck | Refusal {
  try {
    return readDeck(bytes).deck
  } catch (problem) {
    if (problem instanceof NotAnOfficeFile) return refuse('invalid', problem.message)
    if (problem instanceof BrokenXml)
      return refuse('invalid', `${name} is damaged, so we cannot read it. ${problem.message}`)
    throw problem
  }
}
const treeFor = (deck: DeckReader, path: string): Element =>
  deck.tree(path) ?? { name: 'p:sld', attributes: {}, children: [] }
const seenIn = (
  deck: DeckReader,
  program: Program,
  parts: CameParts | undefined,
  like: readonly (SeenSlide | undefined)[] = [],
): readonly SeenSlide[] =>
  deck.slides.flatMap((entry, i) => {
    const seen = seenSlide(
      {
        deck,
        program,
        markOf: parts?.markOf ?? ((t) => t),
        treeOf: parts?.treeOf ?? ((t) => deck.tree(t)),
        inOurTerms: parts?.inOurTerms ?? ((t) => t),
      },
      entry,
      like[i],
    )
    return seen === undefined ? [] : [seen]
  })

interface SlidePair {
  readonly id: SlideId
  readonly entry: SlideEntry
  readonly pair: PairedSlide
}
const stayingMarks = (pairs: readonly SlidePair[]): ReadonlySet<string> =>
  new Set(
    pairs.flatMap(({ id, pair }) =>
      pair.shapes.flatMap((shape) => {
        const next = pair.came.shapes.find((s) => s.id === shape.came),
          here = new Set(next === undefined ? [] : marksOf(next.view.element))
        return marksOf(shape.gave.view.element)
          .filter((mark) => here.has(mark))
          .map((mark) => `${id}/${shape.id}/${mark}`)
      }),
    ),
  )
function takenPair(upload: Upload, { entry, pair }: SlidePair, moved: readonly Moved[]): void {
  const { taking, program } = upload
  const here = moved.filter((m) => m.to === pair),
    used = new Set(everyShape(taking.work.tree(entry.path)).map((s) => numberOfShape(s.element))),
    matched = pair.shapes.flatMap((s) => (s.came === undefined ? [] : [{ id: s.id, seen: s.came, number: s.number }]))
  let next = 1 + Math.max(1, ...[...used, ...matched.map((m) => m.number)].map(Number).filter(Number.isFinite))
  const arriving = here.map((m) => ({ ...m, number: String(next++) })),
    redrawn = redrawnShapes(pair, program),
    named = inOurNames(withoutRedrawn(pair.came.tree, redrawn.by), [...matched, ...arriving], used, taking.context)
  for (const name of redrawn.names)
    taking.note(
      `${program.name} made plain shapes of "${name}". It was left as it was here, and the plain shapes were not taken over`,
    )
  for (const m of arriving) broughtOver(upload, m, entry)
  takenSlide(upload, {
    entry,
    pair: {
      ...pair,
      shapes: [
        ...pair.shapes,
        ...arriving.flatMap((m) =>
          m.from.shapes
            .filter((s) => s.id === m.id)
            .map((s) => ({ ...s, came: m.seen, number: m.number, from: m.from.gave })),
        ),
      ],
    },
    came: { ...pair.came, tree: named.tree },
    idOf: named.idOf,
    leaving: new Set(moved.filter((m) => m.from === pair).map((m) => m.id)),
  })
}

export function cameBack(how: Returning): CameBack | Refusal {
  if (sameBytes(how.gave, how.came)) return { edits: [], asks: [], twins: [], notes: [] }
  const mine = openSnapshot(how.mine),
    gave = opened(how.gave, how.name),
    came = opened(how.came, how.name)
  if (isRefusal(gave)) return gave
  if (isRefusal(came)) return came
  const taking = new TakingOver(mine, openSnapshot(how.mine), how),
    program = savedBy(gave, came),
    precision = { keepsItAll: program.keepsItAll, by: program.keepsItAll ? 0 : 0.06 }
  const mineOfGave = gave.slides.map(
      (s, i) =>
        (
          mine.slides.find((m) => m.path === s.path) ??
          (mine.slides.length === gave.slides.length ? mine.slides[i] : undefined)
        )?.id,
    ),
    listing = new CameParts(taking.work, gave, came, new Map(), taking.context),
    old = seenIn(gave, program, undefined)
  const first = seenIn(came, program, listing),
    slides = matchLists(
      old.map((s) => s.listed),
      first.map((s) => s.listed),
      program.keepsItAll,
    ),
    ids = first.map((_, j) => {
      const i = slides.oldOf[j]
      return (i === undefined ? undefined : mineOfGave[i]) ?? newSlideId(taking.context)
    })
  const isNew = first.map((_, j) => {
      const i = slides.oldOf[j]
      return i === undefined || mineOfGave[i] === undefined
    }),
    paths = new Map(
      first.map((s, j) => [
        s.entry.path,
        mine.slide(ids[j] ?? newSlideId(taking.context))?.path ?? pathForSlide(ids[j] ?? newSlideId(taking.context)),
      ]),
    )
  const parts = new CameParts(taking.work, gave, came, paths, taking.context),
    now = seenIn(
      came,
      program,
      parts,
      first.map((_, j) => old[slides.oldOf[j] ?? -1]),
    )
  const pairs = now.flatMap((seen, j) => {
    const i = slides.oldOf[j],
      was = i === undefined ? undefined : old[i],
      id = ids[j],
      entry = id === undefined ? undefined : mine.slide(id)
    return was === undefined || entry === undefined
      ? []
      : [
          {
            id: entry.id,
            entry,
            pair: pairedSlide(treeFor(mine, entry.path), was, seen, slides.unsure.has(j), program),
          },
        ]
  })
  const inCame = new Set(now.flatMap((s) => marksOf(s.tree))),
    staying = stayingMarks(pairs)
  const upload: Upload = {
    taking,
    parts,
    marks: new FollowingMarks(mine, taking.context, inCame, staying),
    program,
    precision,
    gave,
    came,
  }
  if (came.title.trim() !== '' && came.title !== gave.title)
    taking.put('rename', [{ kind: 'title', title: Schema.decodeUnknownSync(UserText)(came.title) }], 'the title')
  takenSettings(upload)
  takenDesign(upload)
  const lists: SlideLists = {
    inOrder: now.map((seen, j) => ({ id: ids[j] ?? newSlideId(taking.context), came: seen, isNew: isNew[j] === true })),
    gone: old.flatMap((_, i) => {
      const id = mineOfGave[i]
      return slides.nowOf[i] === undefined && id !== undefined ? [id] : []
    }),
    mineOfGave,
  }
  takenOrder(upload, lists)
  const moved = movedBetween(pairs.map(({ id, pair }) => ({ id, pair })))
  for (const pair of pairs) takenPair(upload, pair, moved)
  takenAway(upload, lists)
  takenSections(upload, lists)
  for (const group of slides.twins)
    if (
      group.some((i) => {
        const j = slides.nowOf[i]
        return j === undefined || old[i]?.listed.print !== first[j]?.listed.print
      })
    )
      for (const i of group) {
        const id = mineOfGave[i]
        if (id !== undefined) taking.twin(id)
      }
  checkedPlaces(
    upload,
    pairs.map((p) => p.pair),
    pairs.map((p) => p.id),
  )
  return taking.told
}
