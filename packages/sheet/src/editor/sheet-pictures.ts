import type { Lifetime } from '@office/draw/editor'
import { openPicture, type OpenPicture } from '@office/draw/editor'
import type { WorkbookReader } from '../model/workbook.ts'

export class SheetPictures {
  readonly #pictures = new Map<string, OpenPicture | 'opening' | 'broken'>()
  #book: (() => WorkbookReader) | undefined
  #changed: () => void = () => undefined
  #lifetime: Lifetime | undefined
  readonly begin = (lifetime: Lifetime, book: () => WorkbookReader, changed: () => void): void => {
    this.#lifetime = lifetime
    this.#book = book
    this.#changed = changed
    lifetime.until(() => { for (const p of this.#pictures.values()) if (typeof p === 'object') p.picture.close(); this.#pictures.clear() })
  }
  readonly picture = (media: string): OpenPicture | undefined => {
    const known = this.#pictures.get(media), bytes = known === undefined ? this.#book?.().keptPart(media) : undefined
    if (known !== undefined) return typeof known === 'object' ? known : undefined
    if (bytes === undefined) return undefined
    this.#pictures.set(media, 'opening')
    const settle = (opened: OpenPicture | undefined): void => {
      if (this.#lifetime?.open !== true) { opened?.picture.close(); return }
      this.#pictures.set(media, opened ?? 'broken')
      this.#changed()
    }
    const report = (): void => { settle(undefined); console.warn('A picture of this file could not be drawn') }
    openPicture(media, bytes).then(settle).catch(report)
    return undefined
  }
}
