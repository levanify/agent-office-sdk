import { refuse, type Guard, type Change, type Place, type Refusal, type StoredEdit, type Touch } from '@office/core'
import type { Ask } from '../store/draft-file.ts'
import type { HeldFile } from './held.ts'
import type { OpenFile } from './open-file.ts'

export interface Piece {
  readonly edit: StoredEdit
  readonly theirs: readonly Change[]
  readonly own: readonly Touch[]
  readonly isOver?: true
}
export type Kind = 'asked' | 'content' | 'total' | 'look' | 'meaning' | 'rests'
export interface Hit {
  readonly place: Place
  readonly kind: Kind
  readonly other: Change | undefined
  readonly ask: Ask | undefined
}
export interface Meeting {
  readonly index: number
  readonly hits: readonly Hit[]
  readonly writes: readonly Place[]
  readonly opens: readonly (Place | 'start')[]
}
export interface Stopped {
  readonly index: number
  readonly refusal: Refusal
}
interface Met {
  readonly met: readonly Meeting[]
  readonly stopped: Stopped | undefined
}

const mostPieces = 2_000
export const placeIn = (t: Touch): Place | undefined =>
  'writes' in t ? t.writes : 'joins' in t ? t.joins : 'uses' in t ? t.uses : undefined
const kindOf = (t: Touch): Kind =>
  'joins' in t
    ? 'total'
    : 'opens' in t
      ? 'content'
      : t.what === 'meaning'
        ? 'meaning'
        : 'uses' in t
          ? 'rests'
          : t.what === 'format'
            ? 'look'
            : 'content'
export const written = (touches: readonly Touch[]): ReadonlySet<Place> =>
  new Set(touches.flatMap((t) => ('writes' in t && t.what !== 'meaning' ? [t.writes] : [])))
export const asksAt = ({ place }: Ask): readonly Touch[] => [{ writes: place, what: 'content' }]

function hitsOf(
  file: OpenFile,
  touches: readonly Touch[],
  theirs: readonly Change[],
  asks: readonly Ask[],
): readonly Hit[] {
  const others = theirs.filter((c) => file.clashes(touches, c.recorded.touched)),
    asked = asks.filter((a) => file.clashes(touches, asksAt(a)))
  if (others.length + asked.length === 0) return []
  const hits = new Map<Place, Hit>(
    asked.map((ask) => [ask.place, { place: ask.place, kind: 'asked', other: others.at(-1), ask }]),
  )
  for (const touch of touches) {
    const other = others.findLast((c) => file.clashes([touch], c.recorded.touched)),
      place = placeIn(touch) ?? touches.map(placeIn).find((p) => p !== undefined)
    if (other !== undefined && place !== undefined && !hits.has(place))
      hits.set(place, { place, kind: kindOf(touch), other, ask: undefined })
  }
  return [...hits.values()]
}
export function meetings(
  { file }: HeldFile,
  pieces: readonly Piece[],
  asks: readonly Ask[],
  now: string,
  actor: Pick<Guard, 'principal'>,
): Met {
  const met: Meeting[] = [],
    enough = refuse('again', 'That is all we wanted to know')
  if (pieces.length === 0) return { met, stopped: undefined }
  const tried = file.accept(
    pieces.map((p) => p.edit),
    { now, fresh: 'no' },
    {
      ...actor,
      allow: (touches, _edit, index) => {
        const piece = pieces[index],
          theirs = piece?.theirs ?? [],
          found = hitsOf(file, touches, theirs, asks),
          writes = [...written(touches)]
        const hits =
          found.length > 0 || piece?.isOver !== true
            ? found
            : writes.map((place): Hit => ({ place, kind: 'content', other: theirs.at(-1), ask: undefined }))
        if (hits.length > 0)
          met.push({ index, hits, writes, opens: touches.flatMap((t) => ('opens' in t ? [t.opens[0]] : [])) })
        return index === pieces.length - 1 ? enough : undefined
      },
    },
    'undo',
  )
  if (!('refusal' in tried)) throw new Error('A merge was tried to the end, and not only looked at')
  return { met, stopped: tried.refusal === enough ? undefined : { index: tried.index, refusal: tried.refusal } }
}
export function inSmallerPieces(
  { file }: HeldFile,
  pieces: readonly Piece[],
  { met, stopped }: Met,
): readonly Piece[] | undefined {
  if (pieces.length >= mostPieces) return undefined
  const wanted = new Set([
    ...met.filter((m) => m.hits.some((h) => h.kind === 'asked' || h.kind === 'content')).map((m) => m.index),
    ...(stopped === undefined ? [] : [stopped.index]),
  ])
  const next = pieces.flatMap((piece, i) =>
    wanted.has(i) ? (file.halvesOf(piece.edit)?.map((edit) => ({ ...piece, edit })) ?? [piece]) : [piece],
  )
  return next.length === pieces.length ? undefined : next
}
export function fittedTo(
  { file }: HeldFile,
  pieces: readonly Piece[],
  { index, refusal: { refused } }: Stopped,
  now: string,
  actor: Pick<Guard, 'principal'>,
): Piece | undefined {
  const piece = pieces[index]
  if (piece === undefined || piece.isOver === true || (refused !== 'changed_since' && refused !== 'deleted'))
    return undefined
  const earlier = file.accept(
    pieces.slice(0, index).map((p) => p.edit),
    { now, fresh: 'no' },
    actor,
    'undo',
  )
  if ('refusal' in earlier) return undefined
  try {
    const edit = refused === 'deleted' ? file.whatIsLeft(piece.edit) : file.overWhatIsThere(piece.edit)
    return edit === undefined ? undefined : { ...piece, edit, ...(refused === 'deleted' ? {} : { isOver: true }) }
  } finally {
    file.takeBack(earlier)
  }
}
export function placesWritten({ file }: HeldFile, edit: StoredEdit, now: string): readonly Place[] {
  let all: readonly Place[] = []
  file.accept(
    [edit],
    { now, fresh: 'no' },
    {
      allow: (touches) => {
        all = [...written(touches)]
        return refuse('again', 'That is all we wanted to know')
      },
    },
    'undo',
  )
  return all
}
