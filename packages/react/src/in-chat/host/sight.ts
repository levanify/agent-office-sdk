import type { Lifetime } from '@office/draw/editor'

export class Sight {
  readonly #page: Document
  #inView = true
  constructor(page: Document, life: Lifetime, changed: () => void) {
    this.#page = page
    const watcher = new IntersectionObserver((all) => { const was = this.#inView, now = all.some((one) => one.isIntersecting); this.#inView = now; if (now && !was) changed() })
    watcher.observe(page.documentElement)
    life.until(() => { watcher.disconnect() })
    life.listen<DocumentEventMap, 'visibilitychange'>(page, 'visibilitychange', () => { if (this.isSeen) changed() })
  }
  get isSeen(): boolean { return this.#page.visibilityState === 'visible' && this.#inView }
}
