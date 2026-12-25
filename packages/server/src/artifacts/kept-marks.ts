import type { Place } from '@office/core'

type MarkOf = (place: Place) => string | undefined
export class KeptMarks {
  readonly #fresh: () => MarkOf
  #known = new Map<Place, string | undefined>()
  constructor(fresh: () => MarkOf) {
    this.#fresh = fresh
  }
  readonly now = (): MarkOf => {
    const known = this.#known
    let markOf: MarkOf | undefined
    return (place) => {
      if (known.has(place)) return known.get(place)
      markOf ??= this.#fresh()
      const mark = markOf(place)
      known.set(place, mark)
      return mark
    }
  }
  readonly forget = (): void => {
    this.#known = new Map()
  }
  readonly change = <Result>(run: () => Result): Result => {
    try {
      return run()
    } finally {
      this.forget()
    }
  }
}
