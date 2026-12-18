import type { FontBook } from '@office/draw'
import { openPicture, type Lifetime, type OpenPicture } from '@office/draw/editor'
import type { DocReader } from '../model/doc.ts'

export class DocPictures {
  readonly #pictures = new Map<string, OpenPicture | 'opening' | 'broken'>()
  #doc: (() => DocReader) | undefined
  #fonts: FontBook | undefined
  #changed: () => void = () => undefined
  #lifetime: Lifetime | undefined
  #epoch = 0
  get epoch(): number { return this.#epoch }
  readonly begin = (lifetime: Lifetime, doc: () => DocReader, fonts: FontBook, changed: () => void): void => {
    this.#lifetime = lifetime
    this.#doc = doc
    this.#fonts = fonts
    this.#changed = changed
    lifetime.until(() => { for (const p of this.#pictures.values()) if (typeof p === 'object') p.close(); this.#pictures.clear() })
  }
  readonly picture = (media: string): OpenPicture | undefined => {
    const known = this.#pictures.get(media), fonts = this.#fonts, its = known === undefined ? this.#doc?.().media(media) : undefined
    if (known !== undefined) return typeof known === 'object' ? known : undefined
    if (its === undefined || fonts === undefined) return undefined
    this.#pictures.set(media, 'opening')
    const settle = (opened: OpenPicture | undefined): void => {
      if (this.#lifetime?.open !== true) { opened?.close(); return }
      this.#pictures.set(media, opened ?? 'broken')
      this.#epoch++
      this.#changed()
    }
    const report = (): void => { settle(undefined); console.warn('A picture of this document could not be drawn') }
    openPicture(its.bytes, fonts).then(settle, report)
    return undefined
  }
}
