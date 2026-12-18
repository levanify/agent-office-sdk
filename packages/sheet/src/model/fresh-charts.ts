import type { ChartFiles } from '@office/draw'
import type { Drawing } from './sheet-parts.ts'

export interface ChartNow { readonly files: ChartFiles; readonly broken: string | undefined }
const most = 4
export class FreshCharts {
  readonly #now = new Map<Drawing, ChartNow>()
  readonly of = (drawing: Drawing, work: () => ChartNow | undefined): ChartNow | undefined => {
    const known = this.#now.get(drawing)
    if (known !== undefined) return known
    const now = work(), [oldest] = this.#now.keys()
    if (now === undefined) return undefined
    if (oldest !== undefined && this.#now.size >= most) this.#now.delete(oldest)
    this.#now.set(drawing, now)
    return now
  }
  readonly forget = (): void => { if (this.#now.size > 0) this.#now.clear() }
}
