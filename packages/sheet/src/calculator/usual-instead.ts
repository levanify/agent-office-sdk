import type { Steps } from '@office/core'
import type { RustModule } from './rust-module.ts'

export class UsualInstead {
  #engine: RustModule | undefined
  constructor(engine: RustModule | undefined) {
    this.#engine = engine
  }
  get engine(): RustModule | undefined {
    return this.#engine
  }
  readonly ifItStops = <T>(work: () => T, again: () => T): T => {
    try {
      return work()
    } catch (error) {
      if (this.#engine?.hasStopped(error) !== true) throw error
      this.#engine = undefined
      return again()
    }
  }
}
export function* openedCalmly<T>(
  engine: RustModule | undefined,
  open: (engine: RustModule | undefined) => Steps<T>,
): Steps<T> {
  try {
    return yield* open(engine)
  } catch (error) {
    if (engine?.hasStopped(error) !== true) throw error
    return yield* open(undefined)
  }
}
