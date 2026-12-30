import type { Frame, Instruction } from '../model/drawing.ts'
import { rectangle } from '../text/draw-line.ts'
import type { ChartSpec, Title } from './chart-spec.ts'
import type { ChartWords } from './chart-words.ts'
import { nameOf, shownSeries } from './find-in-chart.ts'
import type { LookPainter } from './paint-looks.ts'
import { manual } from './plot-space.ts'

export const widestEdge = 6
export function titleOf(spec: ChartSpec, mixed: boolean): Title | undefined {
  const list = shownSeries(spec),
    [one] = list,
    own = one === undefined ? 'Chart title' : nameOf(one, 0)
  if (spec.title !== undefined)
    return spec.title.text === '' && spec.title.rich === undefined
      ? { ...spec.title, text: !mixed && list.length === 1 ? own : 'Chart title' }
      : spec.title
  return mixed || spec.titleGone || list.length !== 1 || one?.name === undefined
    ? undefined
    : { text: own, overlay: false }
}
export function drawTitle(
  title: Title,
  whole: Frame,
  { words, looks }: { readonly words: ChartWords; readonly looks: LookPainter },
  sized: boolean,
): { readonly instructions: readonly Instruction[]; readonly below: number } {
  const base = { ...words.base, size: sized ? words.base.size * 1.2 : 18, bold: true },
    style = words.style(title.words, base),
    written =
      title.rich === undefined
        ? words.write(title.text, style, whole.width * 0.9)
        : words.rich(title.rich, style, whole.width * 0.9),
    x = manual(title.layout, 'c:x'),
    y = manual(title.layout, 'c:y')
  const left = x === undefined ? whole.x + (whole.width - written.width) / 2 : whole.x + x * whole.width,
    top = y === undefined ? whole.y + widestEdge : whole.y + y * whole.height,
    frame = { x: left - 4, y: top - 2, width: written.width + 8, height: written.height + 4 }
  return {
    instructions: [
      ...(title.look === undefined
        ? []
        : looks.shape(rectangle(frame.x, frame.y, frame.width, frame.height), frame, title.look, {})),
      ...words.put(written, left, top, 'start', 'start'),
    ],
    below: title.overlay ? 0 : top - whole.y + written.height + 6,
  }
}
