import { power } from '@office/core'
import { child, element, elementsOf, withChildren, type Element } from '@office/ooxml'
import { valueOf } from './assembled.ts'
import type { Chart } from './chart.ts'
import { linesOf } from './chart.ts'
import type { ChartSpec } from './chart-spec.ts'
import { quiet } from './defaults.ts'
import { solid } from './looks.ts'
import { numberScale } from './scale.ts'

export const arrowName = 'Growth arrow'
export interface Arrow { readonly from: { readonly x: number; readonly y: number }; readonly to: { readonly x: number; readonly y: number }; readonly text: string; readonly rate: number }
const share = (layout: Element | undefined, name: string): number | undefined => { const n = Number(valueOf(child(layout, 'c:manualLayout'), name) ?? 'x'); return Number.isFinite(n) ? n : undefined }

type Growth = Extract<ChartSpec['finance'], { readonly kind: 'growth' }>
export interface GrowthEnds { readonly from: number; readonly to: number; readonly start: number; readonly end: number; readonly rate: number }
export function growthFrom(spec: ChartSpec, finance: Growth): GrowthEnds | undefined {
  const { plot } = spec, line = linesOf(spec).find((l) => l.number === finance.series), keys = plot.kind === 'axes' ? plot.rows.keys : [], from = keys.indexOf(finance.fromRow), to = keys.indexOf(finance.toRow), start = line?.values.values[from], end = line?.values.values[to]
  if (from === to || typeof start !== 'number' || typeof end !== 'number' || start <= 0 || end <= 0) return undefined
  return { from, to, start, end, rate: power(end / start, 1 / (finance.periods ?? Math.max(1, Math.abs(to - from)))) - 1 }
}
export function growthArrow(chart: Chart): Arrow | undefined {
  const { finance, plot, layout } = chart.spec
  if (finance?.kind !== 'growth' || plot.kind !== 'axes') return undefined
  const x = share(layout, 'c:x'), y = share(layout, 'c:y'), w = share(layout, 'c:w'), h = share(layout, 'c:h'), { y: axis } = plot.first, ends = growthFrom(chart.spec, finance), count = plot.rows.keys.length
  if (x === undefined || y === undefined || w === undefined || h === undefined || ends === undefined || axis.least === undefined || axis.most === undefined) return undefined
  const { from, to, start, end, rate } = ends, scale = numberScale(axis, undefined, 5)
  const at = (i: number, v: number): { readonly x: number; readonly y: number } => ({ x: x + w * (axis.between ? (i + 0.5) / count : count > 1 ? i / (count - 1) : 0.5), y: Math.max(0.02, y + h * (1 - scale.place(v)) - 0.07) })
  const percent = (rate * 100).toFixed(1)
  return { from: at(from, start), to: at(to, end), rate, text: `CAGR ${rate > 0 ? '+' : ''}${percent === '-0.0' ? '0.0' : percent}%` }
}
const marker = (name: string, x: number, y: number): Element => element(name, {}, [element('cdr:x', {}, [x.toFixed(5)]), element('cdr:y', {}, [y.toFixed(5)])])
const unit = { off: { x: 0, y: 0 }, ext: { cx: 0, cy: 0 } } as const
function shapes(arrow: Arrow, size: number): readonly Element[] {
  const { from, to } = arrow, rising = to.y < from.y, top = Math.min(from.y, to.y), low = Math.max(from.y, to.y), middle = (from.x + to.x) / 2, bottom = (from.y + to.y) / 2 - Math.abs((to.y - from.y) / Math.max(0.01, to.x - from.x)) * 0.14 - 0.015
  const line = element('cdr:relSizeAnchor', {}, [marker('cdr:from', from.x, top), marker('cdr:to', to.x, Math.max(low, top + 0.001)), element('cdr:cxnSp', { macro: '' }, [
    element('cdr:nvCxnSpPr', {}, [element('cdr:cNvPr', { id: 2, name: arrowName }), element('cdr:cNvCxnSpPr')]),
    element('cdr:spPr', {}, [element('a:xfrm', rising ? { flipV: 1 } : {}, [element('a:off', unit.off), element('a:ext', unit.ext)]), element('a:prstGeom', { prst: 'straightConnector1' }, [element('a:avLst')]), element('a:ln', { w: 12_700 }, [solid(quiet), element('a:tailEnd', { type: 'triangle' })])]),
  ])])
  const text = element('cdr:relSizeAnchor', {}, [marker('cdr:from', middle - 0.14, Math.max(0, bottom - 0.08)), marker('cdr:to', middle + 0.14, Math.max(0.08, bottom)), element('cdr:sp', { macro: '', textlink: '' }, [
    element('cdr:nvSpPr', {}, [element('cdr:cNvPr', { id: 3, name: `${arrowName} text` }), element('cdr:cNvSpPr', { txBox: 1 })]),
    element('cdr:spPr', {}, [element('a:xfrm', {}, [element('a:off', unit.off), element('a:ext', unit.ext)]), element('a:prstGeom', { prst: 'rect' }, [element('a:avLst')]), element('a:noFill')]),
    element('cdr:txBody', {}, [element('a:bodyPr', { wrap: 'none', lIns: 0, tIns: 0, rIns: 0, bIns: 0, anchor: 'b' }), element('a:lstStyle'), element('a:p', {}, [element('a:pPr', { algn: 'ctr' }), element('a:r', {}, [element('a:rPr', { lang: 'en-US', sz: Math.round(size * 100), b: 1 }, [solid({ theme: 'tx1' }), element('a:latin', { typeface: '+mn-lt' })]), element('a:t', {}, [arrow.text])])])]),
  ])])
  return [line, text]
}
const nameOf = (anchor: Element): string => elementsOf(anchor).flatMap((shape) => elementsOf(shape).filter((e) => e.name.startsWith('cdr:nv')).map((e) => child(e, 'cdr:cNvPr')?.attributes['name'] ?? '')).join('')
export function overlayFor(chart: Chart, before: Element | undefined, size: number): Element | undefined {
  const arrow = growthArrow(chart), others = before === undefined ? [] : elementsOf(before).filter((e) => !nameOf(e).startsWith(arrowName)), all = [...others, ...(arrow === undefined ? [] : shapes(arrow, size))]
  if (all.length === 0) return undefined
  const root = before ?? element('c:userShapes', { 'xmlns:c': 'http://schemas.openxmlformats.org/drawingml/2006/chart', 'xmlns:a': 'http://schemas.openxmlformats.org/drawingml/2006/main', 'xmlns:cdr': 'http://schemas.openxmlformats.org/drawingml/2006/chartDrawing' })
  return withChildren(root, all)
}
