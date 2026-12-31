import type { ArtifactType, EditPrincipal, Settled, SettledMidway, SettleContext } from '../define/type.ts'
import { replay, type Context, type Prepared, type RawEdit, type Undo } from '../define/edit.ts'
import type { IsOver, Steps } from '../define/steps.ts'
import { clash, type Touch } from '../define/place.ts'
import { isRefusal, refuse, type Refusal } from '../define/refusal.ts'
import type { Recorded, StoredEdit } from './change.ts'

export interface Unsettled extends Pick<Recorded, 'edits' | 'undo' | 'touched'> {
  readonly startsFrom: readonly unknown[]
  readonly midway?: readonly SettledMidway[]
}
export interface HalfDone extends Pick<Recorded, 'edits' | 'undo' | 'touched'> {
  readonly midway: readonly SettledMidway[]
}
export interface Settling extends SettleContext {
  readonly resumes?: HalfDone | undefined
}
export interface Attempt {
  readonly refusal: Refusal
  readonly index: number
  readonly unsettled?: Unsettled
}
export interface Guard {
  readonly principal?: EditPrincipal
  readonly allow?: (touches: readonly Touch[], edit: string, index: number) => Refusal | undefined
  readonly meant?: (touches: readonly Touch[]) => Refusal | undefined
}

export function* openingArtifact<Reader, Writer extends Reader>(
  type: ArtifactType<string, Reader, Writer>,
  snapshot: Uint8Array,
  isOver: IsOver,
): Steps<OpenArtifact<Reader, Writer>> {
  return new OpenArtifact(
    type,
    type.opening === undefined ? snapshot : { opened: yield* type.opening(snapshot, isOver) },
  )
}
export class OpenArtifact<Reader, Writer extends Reader> {
  readonly #type: ArtifactType<string, Reader, Writer>
  #open: Writer | undefined
  constructor(type: ArtifactType<string, Reader, Writer>, from: Uint8Array | { readonly opened: Writer }) {
    this.#type = type
    this.#open = from instanceof Uint8Array ? type.open(from) : from.opened
  }
  get #state(): Writer {
    if (this.#open === undefined) throw new Error('This file is closed')
    return this.#open
  }
  close(): void {
    if (this.#open !== undefined) this.#type.close?.(this.#open)
    this.#open = undefined
  }
  get type(): string {
    return this.#type.name
  }
  get reader(): Reader {
    return this.#state
  }
  save(): Uint8Array {
    return this.#type.save(this.#state)
  }

  get behind(): boolean {
    return this.#type.midway?.behind(this.#state) === true
  }
  request(
    edits: readonly RawEdit[],
    context: Context,
    settle: Settling | undefined,
    guard: Guard = {},
    results: 'up to date' | 'behind' = 'up to date',
  ): Recorded | Attempt {
    this.#type.begin?.(this.#state, 'said')
    const leave = new Error('A result is needed that is not calculated yet'),
      first =
        settle !== undefined
          ? undefined
          : (): void => {
              if (results === 'behind' || this.behind) throw leave
            }
    return this.#together(
      edits,
      settle,
      guard,
      (raw, index, settled) => {
        const edit = this.#type.listed(raw.edit)
        if (edit === undefined) return refuse('invalid', `A ${this.#type.name} has no edit called ${raw.edit}`)
        const { edit: _name, ...input } = raw
        try {
          return edit.prepare(this.#state, input, { ...context, later: edits.slice(index + 1) }, settled)
        } catch (problem) {
          if (problem !== leave) throw problem
          context.leaveToServer?.()
          return refuse('invalid', `${raw.edit} needs results that are not calculated yet`)
        }
      },
      { first, always: results === 'behind' },
    )
  }
  accept(
    edits: readonly StoredEdit[],
    settle: Settling | undefined,
    guard: Guard = {},
    from: 'person' | 'undo' | 'projection' = 'person',
    startsFrom: readonly unknown[] = [],
  ): Recorded | Attempt {
    this.#type.begin?.(this.#state, 'stored')
    return this.#together(
      edits,
      settle,
      guard,
      (stored, _index, settled) => {
        const step = from === 'person' ? this.#type.listed(stored.edit) : this.#type.step(stored.edit)
        if (step === undefined) return refuse('invalid', `A ${this.#type.name} has no edit called ${stored.edit}`)
        const newest = this.#type.inNewestShape(stored)
        return isRefusal(newest) ? newest : step.confirm(this.#state, newest.recorded, settled)
      },
      { startsFrom, authorizes: from !== 'projection' },
    )
  }
  replay(recorded: Pick<Recorded, 'edits' | 'results'>): void {
    for (const stored of recorded.edits) this.#replay(stored)
    if (recorded.results !== undefined) this.#type.putResults(this.#state, recorded.results)
  }
  takeBack(recorded: Pick<Recorded, 'undo' | 'resultsBefore'>): void {
    const putEarlier = (editsBefore: number): void => {
      if (recorded.resultsBefore !== undefined)
        this.#type.midway?.putEarlier(this.#state, recorded.resultsBefore, editsBefore)
    }
    if (recorded.resultsBefore !== undefined) this.#type.putResults(this.#state, recorded.resultsBefore)
    for (const [i, stored] of recorded.undo.entries()) {
      putEarlier(recorded.undo.length - i)
      this.#replay(stored)
    }
    putEarlier(0)
    this.#type.begin?.(this.#state, 'stored')
  }
  clashes(mine: readonly Touch[], theirs: readonly Touch[]): boolean {
    const overlap = this.#type.overlapIn(this.#state)
    return mine.some((a) => theirs.some((b) => clash(a, b, overlap)))
  }
  settle(context: SettleContext): Settled {
    return this.#type.settle(this.#state, context) ?? { after: undefined, before: undefined, count: 0 }
  }

  settledWith({ edits, undo, touched, startsFrom, midway = [] }: Unsettled, context: SettleContext): Settled {
    this.#replayed(edits, midway)
    for (const results of startsFrom) this.#type.startFrom?.(this.#state, results)
    const settled = this.settle(context),
      whole =
        midway.length === 0 ? settled : (this.#type.midway?.joined(this.#state, midway, settled, touched) ?? settled)
    this.takeBack({ undo, resultsBefore: whole.before })
    return settled
  }

  #replayed(edits: readonly StoredEdit[], midway: readonly SettledMidway[]): void {
    let from = 0
    for (const { editsBefore, after } of midway) {
      this.replay({ edits: edits.slice(from, editsBefore), results: after })
      from = editsBefore
    }
    this.replay({ edits: edits.slice(from), results: undefined })
  }

  #replay(stored: StoredEdit): void {
    const step = this.#type.step(stored.edit)
    if (step === undefined) throw new Error(`A ${this.#type.name} has no edit called ${stored.edit}`)
    const newest = this.#type.inNewestShape(stored)
    if (isRefusal(newest)) throw new Error(newest.message)
    replay(step, this.#state, newest.recorded)
  }
  #together<T extends { readonly edit: string }>(
    edits: readonly T[],
    settle: Settling | undefined,
    guard: Guard,
    prepare: (edit: T, index: number, settled: Reader | undefined) => Prepared<Writer> | Refusal,
    {
      startsFrom = [],
      first,
      always = false,
      authorizes = true,
    }: {
      readonly startsFrom?: readonly unknown[]
      readonly first?: (() => void) | undefined
      readonly always?: boolean
      readonly authorizes?: boolean
    },
  ): Recorded | Attempt {
    const authorize = authorizes ? this.#type.authorize : undefined
    const restore = this.#type.checkpoint?.(this.#state)
    const takenBack = (results: unknown): void => {
      this.takeBack({ undo, resultsBefore: results })
      restore?.()
    }
    const resumed = settle?.resumes,
      stopped = new Error('This is too much to calculate here'),
      done: StoredEdit[] = [...(resumed?.edits ?? [])],
      undo: StoredEdit[] = [...(resumed?.undo ?? [])],
      touched: Touch[] = [...(resumed?.touched ?? [])],
      early: SettledMidway[] = [...(resumed?.midway ?? [])],
      isSettledHere = (): boolean => early.at(-1)?.editsBefore === done.length,
      left = (midway: readonly SettledMidway[] | undefined): Unsettled => ({
        edits: done,
        undo,
        touched,
        startsFrom: startsFrom.filter((results) => results !== undefined),
        ...(midway === undefined ? {} : { midway }),
      }),
      joined = (last?: Settled): Settled | undefined => this.#type.midway?.joined(this.#state, early, last, touched)
    const settleNow =
      first ??
      (settle === undefined || startsFrom.length > 0
        ? undefined
        : (): void => {
            if (!this.behind || isSettledHere()) return
            const now = this.settle({ ...settle, fresh: 'no' })
            early.push({ ...now, editsBefore: done.length })
            if (settle.atMost !== undefined && now.unfinished === true) throw stopped
          })
    try {
      if (resumed !== undefined) this.#replayed(resumed.edits, resumed.midway)
      for (const [index, edit] of edits.entries()) {
        if (index < (resumed?.edits.length ?? 0)) continue
        const settled =
            settleNow !== undefined && (always || this.behind)
              ? this.#type.midway?.settlingFirst(this.#state, settleNow)
              : undefined,
          prepared = prepare(edit, index, settled)
        const refused = isRefusal(prepared)
          ? prepared
          : (guard.allow?.(prepared.touches, prepared.edit, index) ??
            authorize?.(
              this.#state,
              { kind: 'edit', edit: prepared.edit, recorded: prepared.recorded, touches: prepared.touches },
              guard.principal,
            ))
        const result = isRefusal(prepared) || refused !== undefined ? refused : prepared.run(this.#state)
        if (isRefusal(prepared) || result === undefined || isRefusal(result)) {
          takenBack(early.length === 0 ? undefined : joined()?.before)
          return { refusal: isRefusal(result) ? result : refuse('invalid', 'Nothing was done'), index }
        }
        done.push({ edit: prepared.edit, version: prepared.version, recorded: prepared.recorded })
        undo.unshift(stored(result))
        touched.push(...prepared.touches)
      }
      if (settle !== undefined)
        for (const results of startsFrom) if (results !== undefined) this.#type.startFrom?.(this.#state, results)
      const last =
          settle === undefined || isSettledHere()
            ? { after: undefined, before: undefined, count: 0 }
            : this.settle(settle),
        settled = early.length === 0 ? last : (joined(last) ?? last)
      if (settle?.atMost !== undefined && last.unfinished === true) {
        takenBack(settled.before)
        return { refusal: tooMuch(), index: 0, unsettled: left(early.length === 0 ? undefined : early) }
      }
      const meant = [...early, last].flatMap((s) => s.meant ?? []),
        no =
          meant.length === 0
            ? undefined
            : (guard.meant?.(meant) ?? authorize?.(this.#state, { kind: 'settled', touches: meant }, guard.principal))
      if (no !== undefined) {
        takenBack(settled.before)
        return { refusal: no, index: 0 }
      }
      return {
        edits: done,
        undo,
        touched: [...touched, ...meant],
        results: settled.after,
        resultsBefore: settled.before,
        moved: settled.count,
      }
    } catch (error) {
      takenBack(early.length === 0 ? undefined : joined()?.before)
      if (error === stopped) return { refusal: tooMuch(), index: 0, unsettled: left(early.slice(0, -1)) }
      throw error
    }
  }
}
const tooMuch = (): Refusal =>
  refuse(
    'too_large',
    'These formulas need more work than we can do here. Use smaller ranges, or fewer of them at a time',
  )
const stored = (undo: Undo<never>): StoredEdit => ({ edit: undo.edit, version: undo.version, recorded: undo.recorded })
