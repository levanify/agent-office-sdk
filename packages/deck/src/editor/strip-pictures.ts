import { PagePainter } from '@office/draw'
import { scrolledTo, surfaceOf, type Lifetime, type Stop } from '@office/draw/editor'
import type { DeckView } from './deck-view.ts'
import type { SlidePage } from './page-drawings.ts'
import { dragOf } from './states/deck-editor.ts'

interface Painted { readonly page: SlidePage | undefined; readonly version: number; readonly epoch: number; readonly width: number }
interface Shown { readonly slide: string; readonly painted: Painted | undefined }
const rest = 24, settled = 180

export class StripPictures {
  readonly #view: DeckView
  readonly #shown = new Map<HTMLCanvasElement, Shown>()
  #painter: PagePainter<Path2D, CanvasImageSource> | undefined
  #lifetime: Lifetime | undefined
  #waits: Stop | undefined
  #painted = 0
  #asked = 0
  constructor(view: DeckView) { this.#view = view }
  get painted(): number { return this.#painted }
  get ready(): boolean { return this.#waits === undefined }
  readonly begin = (lifetime: Lifetime): void => { this.#lifetime = lifetime; lifetime.until(() => { this.#waits = undefined }); this.#later(0) }
  readonly picture = (slide: string) => (canvas: HTMLCanvasElement): (() => void) => {
    this.#shown.set(canvas, { slide, painted: undefined })
    this.#later(0)
    return () => { this.#shown.delete(canvas) }
  }
  readonly forget = (): void => { for (const [canvas, { slide }] of this.#shown) this.#shown.set(canvas, { slide, painted: undefined }); this.changed() }
  readonly changed = (): void => { this.#asked = performance.now(); this.#later(settled) }
  #later(wait: number): void {
    if (this.#waits !== undefined || this.#lifetime === undefined) return
    this.#waits = this.#lifetime.after(wait, () => { this.#waits = undefined; this.#step() })
  }
  #step(): void {
    const { state, writing } = this.#view
    if (dragOf(state) !== undefined || writing?.writer.draft !== undefined) { this.#later(settled); return }
    const early = settled - performance.now() + this.#asked
    if (early > 0) { this.#later(early); return }
    for (const [canvas, one] of this.#shown) if (this.#paint(canvas, one)) { this.#later(rest); return }
  }
  #paint(canvas: HTMLCanvasElement, { slide, painted }: Shown): boolean {
    const { deck, pages, pictures, fonts, host } = this.#view, entry = deck.slides.find((s) => s.id === slide), { width } = scrolledTo(canvas), { version } = host.view(), { epoch } = pictures
    if (entry === undefined || width === 0 || (painted !== undefined && painted.epoch === epoch && painted.width === width && (painted.version === version || (pages.isReady(deck, entry) && pages.page(deck, entry) === painted.page)))) return false
    const page = pages.page(deck, entry), surface = surfaceOf(canvas)
    if (surface === undefined) return false
    this.#shown.set(canvas, { slide, painted: { page, version, epoch, width } })
    const { context } = surface, scale = width / deck.size.width
    this.#painter ??= new PagePainter({ path: (path) => new Path2D(path), picture: pictures.picture }, fonts)
    context.globalAlpha = 1
    context.imageSmoothingQuality = 'high'
    context.fillStyle = '#ffffff'
    context.fillRect(0, 0, surface.width, surface.height)
    if (page === undefined) return true
    context.save()
    context.scale(scale, scale)
    this.#painter.draw(context, page.instructions)
    context.restore()
    this.#painted++
    return true
  }
}
