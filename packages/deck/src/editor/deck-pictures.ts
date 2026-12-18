import { openPicture, type Lifetime, type OpenPicture } from '@office/draw/editor'
import type { DeckReader } from '../model/deck.ts'

export class DeckPictures {
  readonly #pictures = new Map<string, OpenPicture | 'opening' | 'broken'>()
  #deck: (() => DeckReader) | undefined
  #changed: () => void = () => undefined
  #lifetime: Lifetime | undefined
  #epoch = 0
  get epoch(): number { return this.#epoch }
  get opening(): boolean { return [...this.#pictures.values()].includes('opening') }
  readonly begin = (lifetime: Lifetime, deck: () => DeckReader, changed: () => void): void => {
    this.#lifetime = lifetime
    this.#deck = deck
    this.#changed = changed
    lifetime.until(() => { for (const p of this.#pictures.values()) if (typeof p === 'object') p.picture.close(); this.#pictures.clear() })
  }
  readonly picture = (media: string): OpenPicture | undefined => {
    const known = this.#pictures.get(media), its = known === undefined ? this.#deck?.().media(media) : undefined
    if (known !== undefined) return typeof known === 'object' ? known : undefined
    if (its === undefined) return undefined
    this.#pictures.set(media, 'opening')
    const settle = (opened: OpenPicture | undefined): void => {
      if (this.#lifetime?.open !== true) { opened?.picture.close(); return }
      this.#pictures.set(media, opened ?? 'broken')
      this.#epoch++
      this.#changed()
    }
    const report = (): void => { settle(undefined); console.warn('A picture of this deck could not be drawn') }
    openPicture(media, its.bytes).then(settle, report)
    return undefined
  }
}
