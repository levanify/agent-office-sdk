import { Schema } from 'effect'
import { Change, isRefusal, type Context, type RawEdit, type Recorded, type StoredEdit } from '@office/core'
import type { Served } from './open-file.ts'
import { HeldFile } from './held.ts'
import { movedByBoth, moversOf } from './merge-effects.ts'
import { whatFits, type Choice, type Clashing, type Found } from './merged-parts.ts'
import { printOfContent } from '../store/together/transaction.ts'
import type { Piece } from './pieces.ts'

export const now = '2026-12-19T09:00:00',
  settle = { now, fresh: 'no' } as const
export function contextFor(who: string, seed: string): Context {
  let n = 0
  return {
    ids: { next: () => `${seed}${++n}` },
    author: who,
    authorName: who,
    isOwner: true,
    now,
    upload: () => undefined,
    linked: () => undefined,
    source: () => undefined,
  }
}
export class Copy {
  readonly held: HeldFile
  readonly who: string
  #made = 0
  constructor(type: Served, snapshot: Uint8Array, who: string) {
    this.held = new HeldFile({ organisation: 'o', artifact: 'a_1', branch: who }, type.open(snapshot), 0)
    this.who = who
  }
  #keep(recorded: Recorded): void {
    const at = this.held.revision + 1
    this.held.done(
      Schema.decodeUnknownSync(Change)({
        id: `h_${this.who}${at}`,
        revision: at,
        changeId: `c${at}`,
        by: this.who,
        byName: this.who,
        via: 'web',
        session: 's',
        at: '2026-12-19T09:00:00.000Z',
        requestId: `q_${this.who}`,
        undoes: [],
        says: '',
        recorded,
      }),
    )
  }
  readonly edits = (...edits: readonly RawEdit[]): boolean => {
    const done = this.held.file.request(edits, contextFor(this.who, `${this.who}${++this.#made}x`), settle)
    if ('refusal' in done) return false
    this.#keep(done)
    return true
  }
  readonly takes = (edits: readonly StoredEdit[]): Recorded => {
    const done = this.held.file.accept(edits, settle, {}, 'undo')
    if ('refusal' in done) throw new Error(`This does not go in: ${done.refusal.message}`)
    this.#keep(done)
    return done
  }
}
export interface Answered {
  readonly found: Found
  readonly choice: string
}
export interface Merged {
  readonly answers: readonly Answered[]
  readonly pieces: readonly Piece[]
}
const asks = ({ why, marks, sides: { main, draft, merged: both } }: Found): string =>
  printOfContent({ why, marks, main, draft, merged: both })
export function merged(main: Copy, branch: Copy, choose: (found: Found) => Choice): Merged {
  const sides: Clashing = { actor: {}, main: main.held, branch: branch.held, context: contextFor('merge', 'm') },
    theirs = main.held.after(0),
    movers = moversOf(main.held, theirs),
    answers = new Map<string, Answered>()
  const edits = branch.held
    .after(0)
    .flatMap((c) => c.recorded.edits.map((edit): Piece => ({ edit, theirs, own: c.recorded.touched })))
  for (let turn = 0; turn < 20; turn++) {
    const open: Answered[] = [],
      shown = new Map<string, string | undefined>()
    const put = (found: Found): string | undefined => {
      if (shown.has(found.place)) return shown.get(found.place)
      const before = answers.get(found.place),
        known = before !== undefined && asks(before.found) === asks(found) ? before : undefined
      shown.set(found.place, known?.choice)
      if (known === undefined)
        open.push({
          found,
          choice:
            before !== undefined && found.sides.choices.some((c) => c === before.choice)
              ? before.choice
              : choose(found),
        })
      return known?.choice
    }
    const fitting = whatFits(sides, edits, [], now, put)
    for (const found of movedByBoth(sides, fitting, now, movers)) put(found)
    if (open.length === 0)
      return {
        answers: [...answers].filter(([place]) => shown.has(place)).map(([, its]) => its),
        pieces: fitting.pieces,
      }
    for (const its of open) answers.set(its.found.place, its)
  }
  throw new Error('The review does not end')
}
export const opens = (type: Served | undefined, bytes: Uint8Array, name: string): Uint8Array => {
  const read = type?.readOffice(bytes, name)
  if (read === undefined || isRefusal(read)) throw new Error('This file does not open')
  return read.snapshot
}
