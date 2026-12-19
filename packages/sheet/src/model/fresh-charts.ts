import type { ChartFiles } from '@office/draw'
import type { Drawing } from './sheet-parts.ts'

export interface ChartNow { readonly files: ChartFiles; readonly broken: string | undefined }
export type Reach = 'shown' | 'whole'
const most = 4
export class FreshCharts {
  readonly #now = new Map<Drawing, Map<Reach, ChartNow>>()
  readonly of = (drawing: Drawing, reach: Reach, work: () => ChartNow | undefined): ChartNow | undefined => {
    const known = this.#now.get(drawing)?.get(reach)
    if (known !== undefined) return known
    const now = work(), [oldest] = this.#now.keys(), both = this.#now.get(drawing)
    if (now === undefined) return undefined
    if (both !== undefined) { both.set(reach, now); return now }
    if (oldest !== undefined && this.#now.size >= most) this.#now.delete(oldest)
    this.#now.set(drawing, new Map([[reach, now]]))
    return now
  }
  readonly forget = (): void => { if (this.#now.size > 0) this.#now.clear() }
}
