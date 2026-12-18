import type { Lifetime } from '@office/draw/editor'
import { openPicture, type OpenPicture } from '@office/draw/editor'
import type { FontBook } from '@office/draw'
import type { WorkbookReader } from '../model/workbook.ts'

export class SheetPictures {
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
    lifetime.until(() => { for (const p of this.#pictures.values()) if (typeof p === 'object') p.close(); this.#pictures.clear() })
  }
  readonly picture = (media: string): OpenPicture | undefined => {
    const known = this.#pictures.get(media), fonts = this.#fonts, bytes = known === undefined ? this.#book?.().keptPart(media) : undefined
    if (known !== undefined) return typeof known === 'object' ? known : undefined
    if (bytes === undefined || fonts === undefined) return undefined
    this.#pictures.set(media, 'opening')
    const settle = (opened: OpenPicture | undefined): void => {
      if (this.#lifetime?.open !== true) { opened?.close(); return }
      this.#pictures.set(media, opened ?? 'broken')
      this.#changed()
    }
    const report = (): void => { settle(undefined); console.warn('A picture of this file could not be drawn') }
    openPicture(bytes, fonts).then(settle).catch(report)
    return undefined
  }
}
