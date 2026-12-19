import type { Frame } from '@office/draw'
import type { Drawing } from '../model/sheet-parts.ts'
import type { DrawnObject } from './drawings.ts'

interface Kept { readonly drawing: Drawing; readonly width: number; readonly height: number; readonly made: DrawnObject | string }
export class DrawnObjects {
  readonly #make: (drawing: Drawing, frame: Frame) => DrawnObject | string
  readonly #kept = new Map<string, Kept>()
  constructor(make: (drawing: Drawing, frame: Frame) => DrawnObject | string) { this.#make = make }
  readonly changed = (): void => { for (const [id, { made }] of this.#kept) if (typeof made === 'string' || made.readsCells) this.#kept.delete(id) }
  readonly of = (drawing: Drawing, frame: Frame): DrawnObject | string => {
    const { width, height } = frame, known = this.#kept.get(drawing.id)
    if (known?.drawing === drawing && known.width === width && known.height === height) return known.made
    const made = this.#make(drawing, frame)
    this.#kept.set(drawing.id, { drawing, width, height, made })
    return made
  }
}
