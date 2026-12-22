import type { Frame } from '@office/draw'
import type { Drawing } from '../model/sheet-parts.ts'
import type { DrawnObject } from './drawings.ts'

interface Kept {
  readonly drawing: Drawing
  readonly width: number
  readonly height: number
  readonly made: DrawnObject | string
}
type Render = (drawing: Drawing, frame: Frame, previous: DrawnObject | undefined) => DrawnObject | string
export class DrawnObjects {
  readonly #previous = new WeakMap<Drawing, Kept>()
  readonly #make: (drawing: Drawing, frame: Frame) => DrawnObject | string
  readonly #kept = new Map<string, Kept>()
  constructor(make: Render) {
    this.#make = (drawing, frame) => {
      const { width, height } = frame
      const last = this.#previous.get(drawing)
      this.#previous.delete(drawing)
      const previous =
        last?.width === width && last.height === height && typeof last.made !== 'string' ? last.made : undefined
      return make(drawing, frame, previous)
    }
  }
  #upcoming: Kept | undefined
  readonly forgetUpcoming = (): void => {
    this.#upcoming = undefined
  }
  readonly changed = (): void => {
    this.forgetUpcoming()
    for (const [id, item] of this.#kept) {
      const { made } = item
      if (typeof made !== 'string' && !made.readsCells) continue
      if (typeof made !== 'string' && made.chartKey !== undefined) this.#previous.set(item.drawing, item)
      this.#kept.delete(id)
    }
  }
  readonly of = (drawing: Drawing, frame: Frame, use: 'visible' | 'upcoming' = 'visible'): DrawnObject | string => {
    const { width, height } = frame,
      known = this.#kept.get(drawing.id)
    if (known?.drawing === drawing && known.width === width && known.height === height) {
      if (use === 'upcoming') this.forgetUpcoming()
      return known.made
    }
    let ready = this.#upcoming
    if (ready?.drawing !== drawing || ready.width !== width || ready.height !== height) {
      const made = this.#make(drawing, frame)
      ready = { drawing, width, height, made }
    }
    if (use === 'upcoming') this.#upcoming = ready
    else {
      if (this.#upcoming?.drawing.id === drawing.id) this.forgetUpcoming()
      this.#kept.set(drawing.id, ready)
    }
    return ready.made
  }
}
