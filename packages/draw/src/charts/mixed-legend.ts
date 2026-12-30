import type { Frame, Instruction } from '../model/drawing.ts'
import { rectangle } from '../text/draw-line.ts'
import type { ChartSpec } from './chart-spec.ts'
import type { ChartWords } from './chart-words.ts'
import { deletedEntries, keyFor, type ReadyLegend } from './draw-legend.ts'
import { nameOf, shownSeries } from './find-in-chart.ts'
import type { LookPainter } from './paint-looks.ts'
import { manual } from './plot-space.ts'

export function mixedLegend(
  bars: ChartSpec,
  guides: ChartSpec,
  whole: Frame,
  words: ChartWords,
  looks: LookPainter,
): ReadyLegend | undefined {
  const { legend } = bars
  if (legend === undefined) return undefined
  const style = words.style(legend.words),
    em = style.size
  const key = em * 2.8,
    gap = em * 0.3,
    between = em * 0.7
  const side = legend.side === 'left' || legend.side === 'right' || legend.side === 'corner'
  const limit = whole.width * (manual(legend.layout, 'c:w') ?? (side ? 0.36 : 0.96))
  const entries = [bars, guides].flatMap((spec) =>
    shownSeries(spec).flatMap((s, i) =>
      spec.legend?.leftOut.includes(s.number) || deletedEntries(spec.legend).has(i)
        ? []
        : [
            {
              key: keyFor(spec, s, looks).key,
              text: words.write(
                nameOf(s, i + (spec === bars ? 0 : shownSeries(bars).length)),
                style,
                Math.max(1, limit - key - gap),
                'left',
              ),
            },
          ],
    ),
  )
  if (entries.length === 0) return undefined
  const rows: { readonly width: number; readonly height: number; readonly items: typeof entries }[] = []
  let used = 0
  for (const entry of entries) {
    const width = key + gap + entry.text.width
    const row = side || used + between + width > limit ? undefined : rows.pop()
    const items = row?.items ?? []
    items.push(entry)
    used = row === undefined ? width : row.width + between + width
    rows.push({ width: used, height: Math.max(row?.height ?? 0, entry.text.height + 2), items })
  }
  const width = Math.max(...rows.map((r) => r.width)),
    height = rows.reduce((s, r) => s + r.height, 0)
  return {
    width,
    height,
    draw: (left, top) => {
      const frame = { x: left - 3, y: top - 1, width: width + 6, height: height + 2 }
      const out: Instruction[] =
        legend.look === undefined
          ? []
          : [...looks.shape(rectangle(frame.x, frame.y, frame.width, frame.height), frame, legend.look, {})]
      let y = top
      for (const row of rows) {
        let x = side ? left : left + (width - row.width) / 2
        for (const item of row.items) {
          out.push(
            ...item.key({ x, y, width: key, height: row.height }),
            ...words.put(item.text, x + key + gap, y + row.height / 2, 'start', 'middle'),
          )
          x += key + gap + item.text.width + between
        }
        y += row.height
      }
      return out
    },
  }
}
