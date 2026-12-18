import type { Frame, Instruction } from '../model/drawing.ts'
import { attribute, child, type Element } from '@office/ooxml'
import { numberAt, shown, type Categories } from './chart-scales.ts'
import type { ChartSpec } from './chart-spec.ts'
import type { ChartWords, Written } from './chart-words.ts'
import { keyFor } from './draw-legend.ts'
import { labelTextsOf, nameOf, shownSeries } from './find-in-chart.ts'
import { strokeOf, type LookPainter } from './paint-looks.ts'
import { themeShade } from './theme-colours.ts'

const keyWidth = 24
export interface ReadyTable { readonly aside: number; readonly height: number; readonly draw: (plot: Frame, categories: Categories | undefined) => readonly Instruction[] }
export function tableFor(spec: ChartSpec, table: Element, words: ChartWords, looks: LookPainter, width: number): ReadyTable {
  const on = (name: string): boolean => attribute(child(table, name), 'val') !== '0' && child(table, name) !== undefined, { plot } = spec, style = words.style(child(table, 'c:txPr')), keyed = on('c:showKeys'), list = shownSeries(spec), labels = plot.kind === 'dots' ? undefined : plot.rows.labels
  const names = list.map((s, i) => words.write(nameOf(s, i), style, width * 0.25, 'left')), aside = Math.max(0, ...names.map((n) => n.width)) + (keyed ? keyWidth : 0) + 10, line = words.write('Ag', style).height + 4, heights = names.map((n) => Math.max(line, n.height + 4))
  return {
    aside, height: line + heights.reduce((sum, h) => sum + h, 0), draw: (frame, categories) => {
      const stroke = strokeOf(child(table, 'c:spPr'), looks.theme, { line: { ...themeShade('tx1', looks.theme), opacity: 0.3 } }), top = frame.y + frame.height, left = frame.x - aside, right = frame.x + frame.width, out: Instruction[] = [], ys = [top, top + line], count = categories?.count ?? 0
      for (const h of heights) ys.push((ys.at(-1) ?? top) + h)
      const cell = (text: Written, row: number, y: number, h: number): readonly Instruction[] => words.put(text, frame.x + (categories?.centre(row) ?? 0) * frame.width, y + h / 2, 'middle', 'middle')
      for (let row = 0; row < count; row++) {
        out.push(...cell(words.write(labels === undefined ? '' : labels.kind === 'numbers' ? shown(labels.levels[0]?.[row] ?? null, labels.format ?? 'General', spec.from1904) : labelTextsOf(labels, row), style, frame.width / count), row, top, line))
        for (const [i, s] of list.entries()) if ('values' in s) { const v = numberAt(s.values, row); if (v !== undefined) out.push(...cell(words.write(shown(v, s.values.format ?? 'General', spec.from1904), style), row, ys[i + 1] ?? top, heights[i] ?? line)) }
      }
      for (const [i, s] of list.entries()) {
        const y = ys[i + 1] ?? top, h = heights[i] ?? line, name = names[i]
        if (keyed) out.push(...keyFor(spec, s, looks).key({ x: left + 3, y, width: keyWidth - 8, height: h }))
        if (name !== undefined) out.push(...words.put(name, left + (keyed ? keyWidth : 4), y + h / 2, 'start', 'middle'))
      }
      if (stroke === undefined) return out
      const across = on('c:showHorzBorder') ? ys.slice(1).map((y) => `M${left} ${y}H${right}`).join('') : '', down = on('c:showVertBorder') ? Array.from({ length: count + 1 }, (_, i) => `M${frame.x + (categories?.edge(i) ?? 0) * frame.width} ${top}V${ys.at(-1) ?? top}`).join('') : ''
      return [...(across + down === '' ? [] : [{ kind: 'path', path: across + down, stroke } as const]), ...out]
    },
  }
}
