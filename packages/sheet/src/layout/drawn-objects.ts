import type { Frame } from '@office/draw'
import type { Drawing } from '../model/sheet-parts.ts'
import type { DrawnObject } from './drawings.ts'

interface Kept {
  readonly drawing: Drawing
  readonly width: number
  readonly height: number
  readonly made: DrawnObject | string
}
export class DrawnObjects {
  readonly #make: (drawing: Drawing, frame: Frame) => DrawnObject | string
  readonly #kept = new Map<string, Kept>()
  constructor(make: (drawing: Drawing, frame: Frame) => DrawnObject | string) {
    this.#make = make
  }
  #upcoming: Kept | undefined
  readonly forgetUpcoming = (): void => {
    this.#upcoming = undefined
  }
  readonly changed = (): void => {
    this.forgetUpcoming()
    for (const [id, { made }] of this.#kept) if (typeof made === 'string' || made.readsCells) this.#kept.delete(id)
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
