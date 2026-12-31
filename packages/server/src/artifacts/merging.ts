import type { HeldFile } from './held.ts'
import { Stopped } from './signals.ts'
import type { Trouble } from '../artifacts/trouble.ts'
import {
  type Change,
  type EditPrincipal,
  ownData,
  placeFrom,
  type Refusal,
  standing,
  type StoredEdit,
} from '@office/core'
import { Effect, Schema } from 'effect'
import { change as changeRows } from '../store/change.ts'
import type { ReviewItem } from '../store/review-item.ts'
import { freshId, printOfContent } from '../store/together/transaction.ts'
import type { Opened, Work } from './keeper.ts'
import type { Moved, ReliedOn } from './marks.ts'
import { contextFor, zonedNow } from './save.ts'
import { partsOfFile } from './marks.ts'
import {
  cellAt,
  changedBy,
  whatFits,
  withRest,
  type Clashing,
  type Found,
  type Item,
  type Result,
} from './merged-parts.ts'
import { movedByBoth, moversOf } from './merge-effects.ts'
import type { Piece } from './pieces.ts'

const Relied = Schema.Array(
  Schema.Tuple([
    Schema.String,
    Schema.Array(Schema.Tuple([Schema.String, Schema.Struct({ mark: Schema.String, revision: Schema.Finite })])),
  ]),
)
const drafted = Effect.fn('drafted')(function* (
  work: Work,
  main: Opened,
  branch: Opened,
): Effect.fn.Return<{ readonly edits: readonly Piece[]; readonly theirs: readonly Change[] }, Trouble> {
  const mine = standing(branch.held.after(0)),
    undone = new Set(mine.flatMap((c) => c.undoes)),
    began = branch.draft?.began_at ?? 0
  const at = new Map((yield* work.tx.all(changeRows.find, { ids: [...undone] })).map((c) => [c.id, c.revision])),
    sinceOf = (c: Change): number => c.undoes.reduce((least, id) => Math.min(least, at.get(id) ?? least), began)
  yield* work.reach(main.held, Math.min(began, ...mine.map(sinceOf)))
  const after = (since: number): readonly Change[] =>
    standing(main.held.after(since)).filter((c) => c.recorded.touched.length > 0 && !undone.has(c.id))
  return {
    edits: mine.flatMap((c) => {
      const theirs = after(sinceOf(c))
      return c.recorded.edits.map((edit) => ({ edit, theirs, own: c.recorded.touched }))
    }),
    theirs: after(began),
  }
})
const inAnotherFile = 'A place in another file'
interface Asked {
  readonly put: (found: Found) => string | undefined
  readonly items: () => readonly Item[]
}
export function askedIn({ held }: Opened, began: number, kept: ReadonlyMap<string, ReviewItem>): Asked {
  const items = new Map<
    string,
    { readonly found: Found; readonly id: string; readonly based: string; readonly choice: string | undefined }
  >()
  return {
    put: (found) => {
      const {
          why,
          marks = null,
          sides: { main: ours, draft: theirsNow, merged },
        } = found,
        based = printOfContent({ why, marks, main: ours, draft: theirsNow, merged }),
        had = kept.get(found.place),
        same = had?.based_on === based ? had : undefined,
        choice = same?.choice ?? undefined
      const shown = items.get(found.place)
      if (shown !== undefined) return shown.choice
      items.set(found.place, { found, id: same?.id ?? freshId('i'), based, choice })
      return choice
    },
    items: () => {
      const all = [...items.values()],
        places = new Set(all.flatMap(({ found: { at, rest = [] } }) => [at, ...rest.map((r) => r.at)])),
        before = held.asOf(began, () => new Map([...places].map((at) => [at, cellAt(held, at)])))
      const result = ({ shownAt, why, sides, at }: Found): Result => ({
        shownAt,
        why,
        sides: { ...sides, before: before.get(at) },
      })
      return all.map(({ found, id, based, choice }) => ({
        id,
        place: found.place,
        based,
        choice,
        ...result(found),
        rest: (found.rest ?? []).map(result),
      }))
    },
  }
}
export const tryMerge = Effect.fn('tryMerge')(function* (
  work: Work,
  main: Opened,
  branch: Opened,
  principal: EditPrincipal,
  kept: ReadonlyMap<string, ReviewItem>,
  stale: (relied: ReliedOn) => Effect.Effect<readonly Moved[], Trouble>,
): Effect.fn.Return<{ readonly items: readonly Item[]; readonly edits: readonly StoredEdit[] } | Refusal, Trouble> {
  const now = yield* zonedNow(work, main.row.workspace_id),
    { held } = main,
    { edits, theirs } = yield* drafted(work, main, branch),
    { put, items } = askedIn(main, branch.draft?.began_at ?? 0, kept),
    movers = moversOf(held, theirs)
  const refused: Refusal[] = []
  const sides: Clashing = {
      actor: { principal },
      main: held,
      branch: branch.held,
      context: contextFor(work, main.role, now, new Map(), {
        refused: (why) => {
          refused.push(why)
        },
        file: () => undefined,
        upload: () => undefined,
      }),
    },
    asks = branch.draft?.asks ?? []
  const fitting = whatFits(sides, edits, asks, now, put)
  if (fitting.blocked !== undefined) return fitting.blocked
  for (const { place, shownAt, why } of asks)
    if (!fitting.met.has(place))
      put({
        place: `asked ${place}`,
        at: place,
        shownAt,
        why,
        sides: { choices: ['draft'], main: cellAt(held, place), draft: cellAt(branch.held, place) },
      })
  const gone: Moved[] = []
  for (const relied of yield* reliedIn(work, branch)) gone.push(...(yield* stale(relied)))
  const [refusal] = refused
  if (refusal !== undefined) return yield* new Stopped({ refusal })
  const elsewhere = new Map<string, HeldFile | undefined>()
  for (const { file } of gone) if (file !== main.row.id) elsewhere.set(file, (yield* work.opened(file))?.held)
  const reliedOn = [...new Map(gone.map((m) => [`${m.file} ${m.place}`, m])).values()]
    .filter((m) => partsOfFile(m.file).branch === 'main')
    .map((moved): Found => {
      const place = placeFrom(moved.place),
        isHere = moved.file === main.row.id,
        source = isHere ? held : elsewhere.get(moved.file),
        by = isHere ? movers.get(place) : undefined
      return {
        place: `relied ${moved.file} ${moved.place}`,
        ...(isHere ? { at: place } : {}),
        shownAt: isHere ? moved.shownAt : inAnotherFile,
        why: 'The draft was made from this, and it has changed since',
        sides: {
          choices: ['draft'],
          ...(isHere ? {} : { elsewhere: [{ file: partsOfFile(moved.file).artifact, shownAt: moved.shownAt }] }),
          ...(source === undefined ? {} : { main: cellAt(source, place) }),
          ...(isHere ? { draft: cellAt(branch.held, place) } : {}),
          ...changedBy(by),
        },
        marks: source?.file.markOf(place),
      }
    })
  for (const found of withRest('relied', reliedOn)) put(found)
  for (const found of movedByBoth(sides, fitting, now, movers)) put(found)
  return { items: items(), edits: fitting.pieces.map((p) => p.edit) }
})
interface Read {
  readonly mark: string
  readonly revision: number
}
const reliedIn = Effect.fn('reliedIn')(function* (
  work: Work,
  branch: Opened,
): Effect.fn.Return<readonly ReliedOn[], Trouble> {
  const stands = new Set<string>(standing(branch.held.after(0)).map((c) => c.id)),
    layers: Map<string, Map<string, Read>>[] = []
  for (const { id, relied } of yield* work.tx.all(changeRows.reliedIn, {
    branch: branch.held.key.branch,
    artifact: branch.row.id,
  }))
    if (stands.has(id))
      for (const [file, places] of ownData(Relied)(relied ?? []))
        for (const [place, read] of places) {
          const free =
            layers.find((l) => [undefined, read.mark].includes(l.get(file)?.get(place)?.mark)) ??
            new Map<string, Map<string, Read>>()
          if (!layers.includes(free)) layers.push(free)
          free.set(file, (free.get(file) ?? new Map<string, Read>()).set(place, read))
        }
  return layers
})
