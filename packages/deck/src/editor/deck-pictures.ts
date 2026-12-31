import { type Lifetime, type OpenPicture } from '@office/draw/editor'
import { openPicture, beginWith } from '@office/draw/editor/effect'
import type { FontBook } from '@office/draw'
import type { DeckReader } from '../model/deck.ts'

export class DeckPictures {
  readonly #pictures = new Map<string, OpenPicture | 'opening' | 'broken'>()
  #deck: (() => DeckReader) | undefined
  #fonts: FontBook | undefined
  #changed: () => void = () => undefined
  #lifetime: Lifetime | undefined
  #epoch = 0
  get epoch(): number {
    return this.#epoch
  }
  get opening(): boolean {
    return [...this.#pictures.values()].includes('opening')
  }
  readonly begin = (lifetime: Lifetime, deck: () => DeckReader, fonts: FontBook, changed: () => void): void => {
    this.#lifetime = lifetime
    this.#deck = deck
    this.#fonts = fonts
    this.#changed = changed
    lifetime.until(() => {
      for (const p of this.#pictures.values()) if (typeof p === 'object') p.close()
      this.#pictures.clear()
    })
  }
  readonly picture = (media: string): OpenPicture | undefined => {
    const known = this.#pictures.get(media),
      fonts = this.#fonts,
      its = known === undefined ? this.#deck?.().media(media) : undefined
    if (known !== undefined) return typeof known === 'object' ? known : undefined
    if (its === undefined || fonts === undefined) return undefined
    this.#pictures.set(media, 'opening')
    const settle = (opened: OpenPicture | undefined): void => {
      if (this.#lifetime?.open !== true) {
        opened?.close()
        return
      }
      this.#pictures.set(media, opened ?? 'broken')
      this.#epoch++
      this.#changed()
    }
    const report = (): void => {
      settle(undefined)
      console.warn('A picture of this deck could not be drawn')
    }
    beginWith(openPicture(its.bytes, fonts), settle, report)
    return undefined
  }
}
