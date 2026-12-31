import { Effect } from 'effect'
import type { FontBook } from '@office/draw'
import { type Lifetime, type OpenPicture } from '@office/draw/editor'
import { openPicture, guarded, beginWith } from '@office/draw/editor/effect'
import type { DocReader } from '../model/doc.ts'

const crossedBox =
  '<svg xmlns="http://www.w3.org/2000/svg" width="300" height="200" viewBox="0 0 300 200" preserveAspectRatio="none"><path d="M0 0H300V200H0Z" fill="#f1f2f6"/><path d="M1 1H299V199H1ZL299 199M299 1L1 199" fill="none" stroke="#b9bfcc" stroke-width="1.5"/></svg>'

export class DocPictures {
  readonly #pictures = new Map<string, OpenPicture | 'opening'>()
  #doc: (() => DocReader) | undefined
  #fonts: FontBook | undefined
  #changed: () => void = () => undefined
  #lifetime: Lifetime | undefined
  #epoch = 0
  get epoch(): number {
    return this.#epoch
  }
  readonly begin = (lifetime: Lifetime, doc: () => DocReader, fonts: FontBook, changed: () => void): void => {
    this.#lifetime = lifetime
    this.#doc = doc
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
      its = known === undefined ? this.#doc?.().media(media) : undefined
    if (known !== undefined) return typeof known === 'object' ? known : undefined
    if (its === undefined || fonts === undefined) return undefined
    this.#pictures.set(media, 'opening')
    const settle = (opened: OpenPicture | undefined): void => {
      if (opened === undefined || this.#lifetime?.open !== true) {
        opened?.close()
        return
      }
      this.#pictures.set(media, opened)
      this.#epoch++
      this.#changed()
    }
    const report = (): undefined => {
        console.warn('A picture of this document could not be drawn')
        return undefined
      },
      cross = new TextEncoder().encode(crossedBox)
    const own = Effect.catchTag(guarded(openPicture(its.bytes, fonts)), 'NotDone', () => Effect.sync(report))
    beginWith(
      Effect.map(
        Effect.flatMap(own, (opened) => (opened === undefined ? openPicture(cross, fonts) : Effect.succeed(opened))),
        settle,
      ),
      () => undefined,
      report,
    )
    return undefined
  }
}
