import { Effect } from 'effect'
import { restsOnFiles } from '../access/still-stands.ts'
import type { Exactly } from '../artifacts/crossing.ts'
import { NeedsPerson, type Shows } from '../artifacts/keeper.ts'
import type { RestsOn } from '../store/sent.ts'
import { printOfContent } from '../store/together/transaction.ts'

interface Item {
  readonly name: string
  readonly detail: string
  readonly files?: readonly string[]
  readonly exactly?: Exactly
}
interface Asked {
  readonly says: string
  readonly items: readonly Item[]
  readonly belongsTo: unknown
  readonly rests: RestsOn
}
const shown = (all: readonly Asked[]): Shows => ({
  says: [...new Set(all.map((a) => a.says))].join('. '),
  items: all.flatMap((a) => a.items.map(({ name, detail }) => ({ name, detail }))),
})
export class Confirmations {
  #all: readonly Asked[] = []
  ask(asked: Asked): void {
    this.#all = [...this.#all, asked]
  }
  settle(approved: string | undefined, files: readonly string[]): Effect.Effect<void, NeedsPerson> {
    const all = this.#all
    if (all.length === 0) return Effect.void
    const based = printOfContent({
      asked: all.map(({ says, items, belongsTo }) => ({
        says,
        items: items.map(({ name, detail, files: from, exactly }) => ({ name, detail, files: from, exactly })),
        belongsTo,
      })),
      files,
    })
    return approved === based
      ? Effect.void
      : Effect.fail(
          new NeedsPerson({
            shows: shown(all),
            based,
            rests: [
              ...all.flatMap((a) => a.rests),
              ...restsOnFiles(all.flatMap((a) => a.items.flatMap((i) => i.files ?? []))),
            ],
          }),
        )
  }
}
