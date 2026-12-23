import {
  namesInShort,
  type CellReply,
  type Change,
  type ChangedPlace,
  type ChangesAsked,
  type Place,
  type Recorded,
  type Touch,
} from '@office/core'
import type { HeldFile } from './held.ts'
import { cellAt, changedBy, withRest, type Clashing, type Fitting, type Found, type Sides } from './merged-parts.ts'
import { placeIn } from './pieces.ts'
const placesOf = (touches: readonly Touch[]): readonly Place[] => touches.flatMap((t) => placeIn(t) ?? [])
const everything = (): ChangesAsked => ({ read: new Set(), most: Number.POSITIVE_INFINITY, each: true })
export function moversOf(main: HeldFile, changes: readonly Change[]): ReadonlyMap<string, Change> {
  const out = new Map<string, Change>()
  for (const c of changes)
    for (const place of [
      ...placesOf(c.recorded.touched),
      ...main.file.changed(c.recorded, everything()).places.map((p) => p.place),
    ])
      out.set(place, c)
  return out
}
interface Label {
  readonly place: Place
  readonly at: Place
  readonly shownAt: string
  readonly now: CellReply | undefined
  readonly other: Change
}
function labelsOver(
  { file }: HeldFile,
  meant: readonly Touch[],
  moved: readonly ChangedPlace[],
  changes: readonly Change[],
): readonly Label[] {
  return meant.flatMap((touch) => {
    const other = changes.findLast((c) => file.clashes([touch], c.recorded.touched)),
      place = placeIn(touch),
      words = moved.filter(
        (m) => typeof m.now?.value === 'string' && file.clashes([touch], [{ uses: m.place, what: 'meaning' }]),
      ),
      [first] = words,
      at = first?.place ?? place
    return other === undefined || place === undefined || at === undefined
      ? []
      : [
          {
            place,
            at,
            shownAt:
              first === undefined ? (file.shownAt(place) ?? 'a label') : namesInShort(words.map((w) => w.shownAt)),
            now: first?.now,
            other,
          },
        ]
  })
}
interface NotDrafted {
  readonly place: Place
  readonly shownAt: string
  readonly says: string | undefined
  readonly now: CellReply | undefined
  readonly isGone: boolean
}
const areasOf = ({ touched }: Recorded): readonly Place[] => [
  ...new Set(
    touched.flatMap((t) => ('writes' in t && (t.what === 'content' || t.what === 'existence') ? [t.writes] : [])),
  ),
]
const contentsIn = ({ file }: HeldFile, areas: readonly Place[]): ReadonlyMap<Place, string> =>
  new Map(areas.flatMap((p) => [...file.contentIn(p)]))
const saidAt = ({ file }: HeldFile, place: Place): string | undefined => file.contentIn(place).get(place)
function notAsDrafted({ main, branch }: Clashing, tried: Recorded): readonly NotDrafted[] {
  const areas = areasOf(tried),
    drafted = contentsIn(branch, areas),
    merged = contentsIn(main, areas)
  return [...new Set([...merged.keys(), ...drafted.keys(), ...tried.edits.flatMap(main.file.cellsWritten)])].flatMap(
    (place) => {
      const says = merged.get(place) ?? saidAt(main, place)
      return says === (drafted.get(place) ?? saidAt(branch, place))
        ? []
        : [
            {
              place,
              says,
              isGone: main.file.shownAt(place) === undefined,
              shownAt: main.file.shownAt(place) ?? branch.file.shownAt(place) ?? 'a place that was deleted',
              now: cellAt(main, place),
            },
          ]
    },
  )
}
export function movedByBoth(
  { main, branch, context, actor }: Clashing,
  { pieces: edits, agreed }: Pick<Fitting, 'pieces' | 'agreed'>,
  now: string,
  movers: ReadonlyMap<string, Change>,
): readonly Found[] {
  if (edits.every((e) => e.theirs.length === 0)) return []
  let meant: readonly Touch[] = []
  const changes = [...new Set(edits.flatMap((e) => e.theirs))],
    tried = main.file.accept(
      edits.map((e) => e.edit),
      { now, fresh: 'no' },
      {
        ...actor,
        meant: (touches) => {
          meant = touches
          return undefined
        },
      },
      'undo',
    )
  if ('refusal' in tried) return []
  const { places, errors } = main.file.changed(tried, everything()),
    labels = labelsOver(main, meant, places, changes),
    failing = errors.map(({ place, error }) => {
      const at = main.file.placeOf(place)
      return { shownAt: place, error, at, now: cellAt(main, at) }
    })
  const apart = notAsDrafted({ main, branch, context, actor }, tried),
    after = contentsIn(main, areasOf(tried)),
    listed = new Set(places.map((p) => p.place))
  const unsettled = [...after].flatMap(([place, says]): readonly ChangedPlace[] => {
    const now = says.startsWith('=') && !listed.has(place) ? cellAt(main, place) : undefined
    return now === undefined || now.state === 'calculated'
      ? []
      : [{ place, shownAt: main.file.shownAt(place) ?? '', now, wrote: true }]
  })
  main.file.takeBack(tried)
  const gone = [...contentsIn(main, areasOf(tried)).keys()].filter(
      (place) => branch.file.shownAt(place) === undefined && !after.has(place),
    ),
    drafted = branch.asOf(0, () => new Set(gone.filter((place) => branch.file.shownAt(place) !== undefined)))
  const unseen = gone.filter((place) => !drafted.has(place))
  const odd = apart.filter(({ place, says, isGone }) => !agreed.has(place) && (isGone || says !== saidAt(main, place)))
  const shownApart = new Set<Place>([...odd.map((o) => o.place), ...agreed])
  const had = new Map(
    branch
      .after(0)
      .flatMap((c) =>
        branch.file.changed(c.recorded, everything()).errors.map((e) => [branch.file.placeOf(e.place), e.error]),
      ),
  )
  const isNewResult = ({ place, now: merged }: ChangedPlace): boolean => {
    const drafted = cellAt(branch, place)
    return !shownApart.has(place) && drafted?.formula !== undefined && drafted.value !== merged?.value
  }
  const wrong = failing.filter((e) => had.get(e.at) !== e.error && cellAt(main, e.at)?.error !== e.error),
    failed = new Set(wrong.map((e) => e.at))
  const both = [
    ...new Map(
      [...places, ...unsettled]
        .filter(
          (c) =>
            c.now !== undefined &&
            !failed.has(c.place) &&
            (c.wrote === undefined ? movers.has(c.place) : isNewResult(c)),
        )
        .map((c) => [c.place, c]),
    ).values(),
  ]
  const sidesOf = (place: Place | undefined, merged: CellReply | undefined): Sides => ({
    choices: ['draft'],
    main: cellAt(main, place),
    draft: cellAt(branch, place),
    merged,
    ...changedBy(place === undefined ? undefined : movers.get(place)),
  })
  return [
    ...withRest(
      'labels',
      labels.map(({ place, at, shownAt, now: merged, other }) => ({
        place: `label ${place}`,
        at,
        shownAt,
        why: `${other.byName} has put numbers under these words, in version ${other.revision}, and the merge changes what the words say`,
        sides: { ...sidesOf(at, merged), ...changedBy(other) },
        marks: other.id,
      })),
    ),
    ...withRest(
      'both',
      both.map((c) => ({
        place: `result ${c.place}`,
        at: c.place,
        shownAt: main.file.shownAt(c.place) ?? c.shownAt,
        why: 'Both sides changed what this comes to',
        sides: sidesOf(c.place, c.now),
      })),
    ),
    ...withRest(
      'odd',
      odd.map((c) => ({
        place: `odd ${c.place}`,
        at: c.place,
        shownAt: c.shownAt,
        why: c.isGone
          ? 'The draft wrote this where a row or a column is not there any more. It does not go in'
          : 'After the merge, this is neither what the file says now nor what the draft says',
        sides: sidesOf(c.place, c.now),
      })),
    ),
    ...withRest(
      'unseen',
      unseen.map((place) => ({
        place: `unseen ${place}`,
        at: place,
        shownAt: main.file.shownAt(place) ?? 'a new place',
        why: 'This is new in the file, inside a place that the draft empties or takes away. It goes too',
        sides: sidesOf(place, undefined),
      })),
    ),
    ...withRest(
      'errors',
      wrong.map(({ at, shownAt, error, now: merged }) => ({
        place: `error ${at ?? shownAt}`,
        ...(at === undefined ? {} : { at }),
        shownAt: (at === undefined ? undefined : main.file.shownAt(at)) ?? shownAt,
        why: 'After the merge, this has an error',
        sides: sidesOf(at, merged),
        marks: error,
      })),
    ),
  ]
}
