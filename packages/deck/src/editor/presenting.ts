import type { BuildPlayback } from './build-playback.ts'
import { PagePainter } from '@office/draw'
import { takeKeys, Lifetime, surfaceOf, watchSize } from '@office/draw/editor'
import { showOf, slidesOfShow } from '../model/slide-show.ts'
import type { DeckView } from './deck-view.ts'

export function nextShown(view: DeckView, from: string, by: number): string | undefined {
  const { slides } = view.deck,
    show = slidesOfShow(view.deck),
    visible = new Set(show.map((s) => s.id)),
    at = slides.findIndex((s) => s.id === from),
    all = by > 0 ? slides.slice(at + 1) : slides.slice(0, Math.max(0, at)).reverse(),
    shown = all.filter((s) => visible.has(s.id))
  if (!Number.isFinite(by)) return shown.at(-1)?.id
  return shown[Math.abs(by) - 1]?.id ?? (by > 0 && showOf(view.deck).loop ? show[0]?.id : undefined)
}
export const presentedOn =
  (view: DeckView, slide: string, clock?: BuildPlayback) =>
  (canvas: HTMLCanvasElement): (() => void) => {
    const lifetime = new Lifetime(),
      painter = new PagePainter<Path2D, CanvasImageSource>(
        { path: (path) => new Path2D(path), picture: view.pictures.picture },
        view.fonts,
      )
    takeKeys(canvas)
    let last: readonly unknown[] = []
    const paint = (): void => {
      const { deck, shown, pictures } = view,
        entry = deck.slides.find((s) => s.id === slide),
        surface = surfaceOf(canvas),
        page = entry === undefined ? undefined : shown.page(entry)
      if (surface === undefined) return
      const { context, width, height } = surface,
        key = [page, pictures.epoch, width, height, clock?.version],
        { size } = deck,
        scale = Math.min(width / size.width, height / size.height)
      if (key.length === last.length && key.every((x, i) => x === last[i])) return
      last = key
      context.fillStyle = '#000000'
      context.fillRect(0, 0, width, height)
      if (page === undefined) return
      context.save()
      context.translate((width - size.width * scale) / 2, (height - size.height * scale) / 2)
      context.scale(scale, scale)
      context.beginPath()
      context.rect(0, 0, size.width, size.height)
      context.clip()
      context.fillStyle = '#ffffff'
      context.fillRect(0, 0, size.width, size.height)
      painter.draw(context, clock?.frame(page).instructions ?? page.instructions)
      context.restore()
    }
    lifetime.until(watchSize(canvas, paint))
    lifetime.follow((go) => view.followers.follow('frame', go), paint)
    if (clock !== undefined) lifetime.follow((go) => clock.followers.follow('frame', go), paint)
    paint()
    return lifetime.close
  }
