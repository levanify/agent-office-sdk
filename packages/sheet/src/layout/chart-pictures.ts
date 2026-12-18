import type { Frame } from '@office/draw'
import type { Drawing } from '../model/sheet-parts.ts'
import type { ChartPicture } from './drawings.ts'

interface Kept { readonly drawing: Drawing; readonly width: number; readonly height: number; readonly made: ChartPicture | string }
export class ChartPictures {
  readonly #make: (drawing: Drawing, frame: Frame) => ChartPicture | string
  readonly #kept = new Map<string, Kept>()
  constructor(make: (drawing: Drawing, frame: Frame) => ChartPicture | string) { this.#make = make }
  readonly changed = (): void => { this.#kept.clear() }
  readonly of = (drawing: Drawing, frame: Frame): ChartPicture | string => {
    const { width, height } = frame, known = this.#kept.get(drawing.id)
    if (known?.drawing === drawing && known.width === width && known.height === height) return known.made
    const made = this.#make(drawing, frame)
    this.#kept.set(drawing.id, { drawing, width, height, made })
    return made
  }
}
