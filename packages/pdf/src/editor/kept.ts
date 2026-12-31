import { Deferred, Effect } from 'effect'
import type { FileHost } from '@office/core'
import { Followers, Lifetime, type Followed, type Stop } from '@office/draw/editor'
import { beginWith, type Asked } from '@office/draw/editor/effect'
import type { PdfDocument } from '../model/pdf-document.ts'

export type Host = FileHost<PdfDocument>
export interface Answer<Value> {
  readonly revision: number
  readonly value: Value
}
export interface Known<Value> {
  readonly revision?: number
  readonly value?: Value
  readonly error?: string
}
const nothingYet = Object.freeze({})
const mostKept = 48

export class Kept<Value> implements Followed {
  readonly #host: Host
  readonly #load: (key: string) => Asked<Answer<Value>>
  readonly #followers = new Followers()
  readonly #known = new Map<string, Known<Value>>()
  readonly #asked = new Map<string, number>()
  readonly #wanted = new Map<string, number>()
  readonly #loading = new Set<Deferred.Deferred<void>>()
  #life: Lifetime | undefined
  constructor(host: Host, load: (key: string) => Asked<Answer<Value>>) {
    this.#host = host
    this.#load = load
  }
  readonly read = (key: string): Known<Value> => this.#known.get(key) ?? nothingYet
  readonly follow = (key: string, go: () => void): Stop => {
    const stop = this.#followers.follow(key, go)
    this.#wanted.set(key, (this.#wanted.get(key) ?? 0) + 1)
    if (this.#life === undefined) {
      this.#life = new Lifetime()
      this.#life.follow(this.#host.subscribe, this.#refresh)
    }
    this.#ask(key)
    return () => {
      stop()
      const left = (this.#wanted.get(key) ?? 1) - 1
      if (left > 0) this.#wanted.set(key, left)
      else this.#wanted.delete(key)
      if (this.#wanted.size > 0) return
      this.#life?.close()
      this.#life = undefined
    }
  }
  readonly settled = Effect.andThen(
    Effect.promise(() => Promise.resolve()),
    Effect.suspend(() => Effect.forEach([...this.#loading], Deferred.await, { discard: true })),
  )
  readonly #refresh = (): void => {
    for (const key of this.#wanted.keys()) this.#ask(key)
  }
  readonly #ask = (key: string): void => {
    const { revision, connected } = this.#host.view()
    if (!connected || this.#asked.get(key) === revision) return
    this.#asked.set(key, revision)
    const loading = Deferred.makeUnsafe<void>()
    const settle = (known: Known<Value>): void => {
      if (this.#asked.get(key) === revision) this.#put(key, known)
      this.#loading.delete(loading)
      Deferred.doneUnsafe(loading, Effect.void)
    }
    this.#loading.add(loading)
    beginWith(this.#load(key), settle, ({ message }) => {
      settle({ ...this.read(key), error: message })
    })
  }
  readonly #put = (key: string, known: Known<Value>): void => {
    this.#known.delete(key)
    this.#known.set(key, known)
    for (const old of this.#known.keys()) {
      if (this.#known.size <= mostKept) break
      if (this.#wanted.has(old)) continue
      this.#known.delete(old)
      this.#asked.delete(old)
    }
    this.#followers.tell(key)
  }
}
