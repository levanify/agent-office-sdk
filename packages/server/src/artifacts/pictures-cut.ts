import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { createHash } from 'node:crypto'
import { isRefusal, type Cut, type PictureCutter, type Refusal } from '@office/core'
import type { Work } from './keeper.ts'

const nameOf = (picture: Uint8Array, { left, top, right, bottom }: Cut): string =>
  `${createHash('sha256').update(picture).digest('hex')} ${[left, top, right, bottom].join()}`

export class PicturesCut {
  readonly #done = new Map<string, Uint8Array | undefined>()
  #wanted = new Map<string, { readonly picture: Uint8Array; readonly cut: Cut }>()
  again(): PictureCutter {
    const wanted = new Map<string, { readonly picture: Uint8Array; readonly cut: Cut }>()
    this.#wanted = wanted
    return (picture, cut) => {
      const name = nameOf(picture, cut)
      if (!this.#done.has(name)) wanted.set(name, { picture, cut })
      return this.#done.get(name)
    }
  }
  get isComplete(): boolean {
    return this.#wanted.size === 0
  }
  cutNow(work: Work): Effect.Effect<Refusal | undefined, Trouble> {
    return Effect.gen({ self: this }, function* () {
      const wanted = [...this.#wanted],
        its = yield* work.apart('cut', wanted.map(([name]) => name).join(' '), () =>
          Effect.succeed({ takes: { pictures: wanted.map(([, one]) => one) }, revision: 0 }),
        )
      if (isRefusal(its)) return its
      for (const [i, [name]] of wanted.entries()) this.#done.set(name, its.made[i])
      return undefined
    })
  }
}
