import { advanceAt, placeItems } from '@office/draw'
import { innerFrame, type LaidText } from './shape-text.ts'

export function* fitRanges({ settings, layout, frame, scale }: LaidText, height: number) {
  const inner = innerFrame(frame, settings),
    turned = settings.turn !== 0
  const top = turned ? 0 : inner.y,
    bottom = top + (turned ? inner.width : inner.height)
  const { count, gap } = settings.columns
  const width = ((turned ? inner.height : inner.width) - gap * (count - 1)) / count
  let offset = 0,
    previous = 0,
    number = 0
  for (const { line, paragraph, laid, left, top: y, column } of layout.lines) {
    number++
    if (line.from === 0 && paragraph > 0) offset += previous + 1
    previous = laid.shaped.text.length
    const down = y < top - 0.01 || y + line.height > bottom + 0.01
    const edge = (turned ? 0 : inner.x) + column * (width + gap)
    for (const part of placeItems(laid, line).toSorted((a, b) => a.from - b.from)) {
      const backwards = part.level % 2 === 1
      let pen = left + part.x + (backwards ? part.width : 0),
        from = part.from,
        outside = false
      const segment = (to: number) => {
        const wide = turned ? down : outside,
          tall = turned ? outside : down
        return {
          from: offset + from,
          to: offset + to,
          paragraph: paragraph + 1,
          line: number,
          text: laid.shaped.text.slice(from, to),
          font: part.item.run.font.family,
          size: part.item.run.size,
          rendered: part.item.size,
          scale: scale.font,
          fit: settings.fit,
          minFont: settings.minFont,
          height,
          overflow: [...(wide ? ['width'] : []), ...(tall ? ['height'] : [])],
          clipped: (settings.cut && tall) || (settings.cutSides === true && wide),
        }
      }
      for (let i = part.from; i < part.to; i++) {
        const advance = advanceAt(laid.shaped, line, i)
        if (advance === 0 && i > part.from) continue
        const next = pen + (backwards ? -advance : advance)
        const over = Math.min(pen, next) < edge - 0.01 || Math.max(pen, next) > edge + width + 0.01
        if (i > from && (over !== outside || i - from >= 512)) {
          yield segment(i)
          from = i
        }
        outside = over
        pen = next
      }
      yield segment(part.to)
    }
  }
}
