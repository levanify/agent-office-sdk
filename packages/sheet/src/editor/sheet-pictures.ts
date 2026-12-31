import { Effect } from 'effect'
import type { Lifetime, Stop } from '@office/draw/editor'
import { type OpenPicture } from '@office/draw/editor'
import { openPicture, beginWith } from '@office/draw/editor/effect'
import type { FontBook } from '@office/draw'
import type { WorkbookReader } from '../model/workbook.ts'
import type { DrawnObjects } from '../layout/drawn-objects.ts'
import { isLeftOut } from '../layout/drawings.ts'
import type { Panes } from './panes.ts'
import type { Placed } from './sheet-marks.ts'
import type { SheetView } from './sheet-view.ts'

const pause = 100
const frameBudget = 1000 / 60

export class SheetPictures {
  #cancel: Stop | undefined
  #active: DrawnObjects | undefined
  readonly #pictures = new Map<string, OpenPicture | 'opening' | 'broken'>()
  #book: (() => WorkbookReader) | undefined
  #fonts: FontBook | undefined
  #changed: () => void = () => undefined
  #lifetime: Lifetime | undefined
  readonly begin = (lifetime: Lifetime, book: () => WorkbookReader, fonts: FontBook, changed: () => void): void => {
    this.#lifetime = lifetime
    this.#book = book
    this.#fonts = fonts
    this.#changed = changed
    lifetime.until(() => {
      this.#active?.forgetUpcoming()
      this.#active = undefined
      this.#cancel = undefined
      for (const p of this.#pictures.values()) if (typeof p === 'object') p.close()
      this.#pictures.clear()
    })
  }
  readonly afterPaint = (view: SheetView, page: Document, panes: Panes): void => {
    this.#cancel?.()
    const { metrics } = panes,
      { lifetime, version } = view
    if (this.#active !== metrics.objects) {
      this.#active?.forgetUpcoming()
      this.#active = metrics.objects
    }
    if (metrics.sheet.parts.drawings.length === 0) return
    let retries = 2
    const prepare = (deadline: IdleDeadline): void => {
      this.#cancel = undefined
      if (view.panes !== panes || version !== view.version || metrics.sheet !== view.sheet) return
      if (deadline.timeRemaining() < frameBudget) {
        if (retries > 0) {
          retries--
          this.#cancel = lifetime.idle(page, prepare)
        }
        return
      }
      const pane = panes.list.find((p) => !p.stillRows && !p.stillColumns)
      if (pane === undefined) return
      const seen = metrics.frameOf(pane.seen)
      let nearest: Placed | undefined
      for (const item of view.measured().marks.drawings) {
        if (deadline.timeRemaining() < frameBudget) return
        const { drawing, frame } = item
        if (
          drawing.kind !== 'chart' ||
          frame.width <= 0 ||
          frame.height <= 0 ||
          frame.y <= seen.y + seen.height ||
          frame.x > seen.x + seen.width ||
          frame.x + frame.width < seen.x ||
          isLeftOut(drawing)
        )
          continue
        if (nearest === undefined || frame.y < nearest.frame.y) nearest = item
      }
      if (nearest === undefined) metrics.objects.forgetUpcoming()
      else if (deadline.timeRemaining() >= frameBudget) metrics.objects.of(nearest.drawing, nearest.frame, 'upcoming')
    }
    this.#cancel = lifetime.after(pause, () => {
      this.#cancel = lifetime.idle(page, prepare)
    })
  }
  readonly picture = (media: string): OpenPicture | undefined => {
    const known = this.#pictures.get(media),
      fonts = this.#fonts,
      bytes = known === undefined ? this.#book?.().keptPart(media) : undefined
    if (known !== undefined) return typeof known === 'object' ? known : undefined
    if (bytes === undefined || fonts === undefined) return undefined
    this.#pictures.set(media, 'opening')
    const settle = (opened: OpenPicture | undefined): void => {
      if (this.#lifetime?.open !== true) {
        opened?.close()
        return
      }
      this.#pictures.set(media, opened ?? 'broken')
      this.#changed()
    }
    const report = (): void => {
      settle(undefined)
      console.warn('A picture of this file could not be drawn')
    }
    beginWith(Effect.map(openPicture(bytes, fonts), settle), () => undefined, report)
    return undefined
  }
}
