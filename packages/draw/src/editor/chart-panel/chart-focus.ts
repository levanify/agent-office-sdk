import type { ChartTarget } from '../../charts/chart-targets.ts'

export function nextMark(marks: readonly ChartTarget[], picked: ChartTarget | undefined, key: string): ChartTarget | undefined {
  const horizontal = key === 'ArrowRight' || key === 'ArrowLeft', forward = key === 'ArrowRight' || key === 'ArrowDown'
  if (!horizontal && key !== 'ArrowUp' && key !== 'ArrowDown') return undefined
  const step = forward ? 1 : -1
  let nearest: ChartTarget | undefined, first: ChartTarget | undefined
  const index = (mark: ChartTarget): number => horizontal ? mark.point : mark.series
  const earlier = (a: ChartTarget, b: ChartTarget): boolean => {
    if (index(a) !== index(b)) return step * (index(a) - index(b)) < 0
    if (horizontal) return a.series < b.series
    return Math.abs(a.point - (picked?.point ?? 1)) < Math.abs(b.point - (picked?.point ?? 1))
  }
  for (const mark of marks) {
    if (horizontal && picked !== undefined && mark.seriesId !== picked.seriesId) continue
    if (first === undefined || earlier(mark, first)) first = mark
    if (picked !== undefined && step * (index(mark) - index(picked)) > 0 && (nearest === undefined || earlier(mark, nearest))) nearest = mark
  }
  return nearest ?? first
}

export function paintMark(context: CanvasRenderingContext2D, { frame, radius, sector }: ChartTarget, scale: number, colour: string): void {
  context.beginPath()
  if (radius === undefined) context.rect(frame.x, frame.y, frame.width, frame.height)
  else {
    const x = frame.x + radius, y = frame.y + radius, start = ((sector?.from ?? 0) - 90) * Math.PI / 180, end = start + (sector?.sweep ?? 360) * Math.PI / 180
    context.arc(x, y, radius, start, end)
    if (sector !== undefined) {
      if (sector.inner > 0) context.arc(x, y, sector.inner, end, start, true)
      else if (sector.sweep < 360) context.lineTo(x, y)
      context.closePath()
    }
  }
  context.strokeStyle = '#FFFFFF'
  context.lineWidth = 4 / scale
  context.stroke()
  context.strokeStyle = colour
  context.lineWidth = 2 / scale
  context.stroke()
}
