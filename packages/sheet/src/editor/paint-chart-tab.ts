import type { PagePainter } from '@office/draw'
import type { Surface } from '@office/draw/editor'
import type { SheetView } from './sheet-view.ts'

export function paintChartTab(
  view: SheetView,
  { context, width, height }: Surface,
  painter: PagePainter<Path2D, CanvasImageSource>,
): void {
  const { metrics, marks } = view.measured(),
    first = marks.drawings[0]
  if (first === undefined || first.frame.width <= 0 || first.frame.height <= 0) return
  const { drawing, frame } = first
  const made = metrics.objects.of(drawing, frame)
  if (typeof made === 'string') {
    context.fillStyle = '#333333'
    context.fillText(made, 16, 32)
    return
  }
  const scale = Math.min(width / frame.width, height / frame.height)
  context.save()
  context.translate((width - frame.width * scale) / 2, (height - frame.height * scale) / 2)
  context.scale(scale, scale)
  painter.draw(context, made.instructions)
  context.restore()
}
