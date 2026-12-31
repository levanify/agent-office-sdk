import {
  atLeast,
  namesInShort,
  placesIn,
  refuse,
  standing,
  type Change,
  type Guard,
  type Refusal,
  type Role,
  type Touch,
} from '@office/core'
import { type HeldFile } from './held.ts'
import { type Opened } from './keeper.ts'
import type { Judge } from './save.ts'

export const guardFor = (opened: Opened, role: Role, judge: Judge, editsNeed: Role = 'editor'): Guard => ({
  allow: (touches, edit) => {
    const needs = opened.type.edits.find((e) => e.name === edit)?.role ?? editsNeed
    return atLeast(role, needs) ? judge(touches) : refuse('not_allowed', `${edit} needs the role ${needs}`)
  },
  meant: judge,
})
const isInside = /^[a-z]{1,2}_/
function placeInWords(held: HeldFile, touch: Touch): string | undefined {
  const place =
      'writes' in touch ? touch.writes : 'uses' in touch ? touch.uses : 'joins' in touch ? touch.joins : undefined,
    last = place === undefined ? undefined : placesIn(place).at(-1)
  return place === undefined
    ? 'this place'
    : (held.file.shownAt(place) ?? (last === undefined || isInside.test(last) ? undefined : last))
}
const mostNamed = 5
const withoutPlace = (touches: readonly Touch[]): readonly Touch[] => touches.filter((t) => !('joins' in t))
export class ChangedByOthers {
  readonly #held: HeldFile
  readonly #request: string | undefined
  readonly #after: number
  readonly #leaveOut: (change: Change) => boolean
  readonly #met = new Map<Change, Set<string>>()
  constructor(held: HeldFile, after: number, leaveOut: (change: Change) => boolean, request?: string) {
    this.#request = request
    this.#held = held
    this.#after = after
    this.#leaveOut = leaveOut
  }
  meets(touches: readonly Touch[]): void {
    const held = this.#held
    for (const other of standing(held.after(this.#after))) {
      const theirs = other.recorded.touched,
        isSame = this.#request !== undefined && other.requestId === this.#request
      const clash = (mine: readonly Touch[]): boolean =>
        held.file.clashes(mine, isSame ? withoutPlace(theirs) : theirs) ||
        (isSame && held.file.clashes(withoutPlace(mine), theirs))
      if (theirs.length === 0 || this.#leaveOut(other) || !clash(touches)) continue
      const clashing = touches.filter((t) => clash([t])),
        written = clashing.filter((t) => 'writes' in t),
        places = this.#met.get(other) ?? new Set()
      for (const t of written.length > 0 ? written : clashing) {
        const named = placeInWords(held, t)
        if (named !== undefined) places.add(named)
      }
      this.#met.set(other, places)
    }
  }
  get refusal(): Refusal | undefined {
    const all = [...this.#met].sort(([a], [b]) => b.revision - a.revision),
      shown = all
        .slice(0, mostNamed)
        .map(
          ([other, places]) =>
            `${other.byName} has changed ${places.size === 0 ? 'or deleted what this needs' : namesInShort([...places])} since, in version ${other.revision}${other.says === '' ? '' : `: ${other.says}`}`,
        )
    if (this.#request !== undefined && all.some(([c]) => c.requestId === this.#request))
      shown.push(
        'You changed this in the same request, after the revision that you sent. Read the affected places again and send the latest "seen" and revision',
      )
    return shown.length === 0
      ? undefined
      : refuse(
          'changed_since',
          [...shown, ...(all.length > mostNamed ? [`${all.length - mostNamed} more changes are in the way`] : [])].join(
            '. ',
          ),
        )
  }
}
export function someoneElse(
  held: HeldFile,
  touches: readonly Touch[],
  after: number,
  leaveOut: (change: Change) => boolean,
): Refusal | undefined {
  const others = new ChangedByOthers(held, after, leaveOut)
  others.meets(touches)
  return others.refusal
}
export function someoneHolds(held: HeldFile, touches: readonly Touch[], connection: string): Refusal | undefined {
  for (const hold of held.holds.values())
    if (hold.connection !== connection && held.file.clashes(touches, [{ uses: hold.place, what: 'content' }]))
      return refuse(
        'locked',
        `${hold.name} is typing in ${placeInWords(held, { uses: hold.place, what: 'content' }) ?? 'this place'}`,
      )
  return undefined
}
