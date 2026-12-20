import { drawChart, plainTheme, type FontBook, type Frame } from '@office/draw'
import { chartFor, colourOf, grids, hasOwnColours, isLined, randomDrawing, type Cell, type Drawing, type Limits } from './random-charts.ts'
import { corners, readAxis, seenIn, type DrawnPath, type DrawnText, type Place, type ReadAxis, type Seen } from './drawn-marks.ts'

export interface Proof { readonly seed: number; readonly said: string; readonly wrong: readonly string[]; readonly refused: string | undefined; readonly measured: boolean }
const near = 0.8, edge = 2, low = 0.7, quiet: ReadonlySet<string> = new Set(['no_numbers', 'bad_limits', 'different_lengths'])
interface Measured { readonly place: (v: number) => number; readonly low: number; readonly high: number }

function measure(axis: ReadAxis, limits: Limits, from: number, to: number): Measured | undefined {
  const [first] = axis.labels, last = axis.labels.at(-1), { log } = limits, of = (v: number): number => (log === undefined ? v / 4 : Math.log(v)), back = (n: number): number => (log === undefined ? n * 4 : Math.exp(n))
  if (first === undefined || last === undefined || first.value === last.value || Math.abs(first.at - last.at) < 8 || axis.isCrowded) return undefined
  const a = of(first.value), b = of(last.value), valueAt = (at: number): number => back(a + (at - first.at) / (last.at - first.at) * (b - a)), ends = [valueAt(from), valueAt(to)]
  return { place: (v) => first.at + (of(v) - a) / (b - a) * (last.at - first.at), low: Math.min(...ends), high: Math.max(...ends) }
}
const isRound = (step: number): boolean => { const digits = Number(Math.abs(step).toExponential(6).split('e')[0]); return [1, 2, 5, 10].some((n) => Math.abs(digits - n) < 1e-4) }
function axisFaults(name: string, axis: ReadAxis, limits: Limits, seen: readonly number[], scale: Measured, length: number, isPercent: boolean): readonly string[] {
  const wrong: string[] = [], { labels, lines } = axis, [first] = labels, last = labels.at(-1), least = Math.min(...seen), most = Math.max(...seen), span = scale.high - scale.low, loose = Math.abs(span) * 1e-3
  if (first === undefined || last === undefined) return []
  const values = labels.map((l) => l.value), places = labels.map((l) => l.at), forward = places.every((p, i) => i === 0 || p > (places[i - 1] ?? p)), backward = places.every((p, i) => i === 0 || p < (places[i - 1] ?? p))
  if (!values.every((v, i) => i === 0 || v > (values[i - 1] ?? v)) || !(forward || backward)) wrong.push(`${name}: the numbers are out of order: ${values.join(' ')}`)
  const gaps = lines.slice(1).map((at, i) => Math.abs(at - (lines[i] ?? at)))
  if (gaps.some((g) => Math.abs(g - (gaps[0] ?? g)) > near)) wrong.push(`${name}: the lines are not at equal distances`)
  if (labels.some((l) => Math.abs(scale.place(l.value) - l.at) > near)) wrong.push(`${name}: a number stands beside the wrong line: ${values.join(' ')}`)
  if (seen.length > 0 && Number.isFinite(span)) {
    if (limits.least === undefined && least < scale.low - loose && !(limits.log !== undefined && least < 1e-290)) wrong.push(`${name}: ${least} lies below the axis, which begins at ${scale.low}`)
    if (limits.most === undefined && most > scale.high + loose) wrong.push(`${name}: ${most} lies above the axis, which ends at ${scale.high}`)
  }
  if (limits.log !== undefined || limits.every !== undefined) return wrong
  const step = last.value / (last.line - first.line) - first.value / (last.line - first.line)
  if (!isRound(step)) wrong.push(`${name}: the step ${step} is not round`)
  if (limits.least === undefined && Math.abs(first.value / step - Math.round(first.value / step)) > 1e-4 + Math.abs(first.value / step) * 1e-9 && first.value > -1e308) wrong.push(`${name}: ${first.value} is not a whole number of steps of ${step}`)
  if (most - least < 1e-290 && most !== least) return wrong
  if (!isPercent && limits.least === undefined && limits.most === undefined) {
    const isBelow = least < 0 && most <= 0, [close, distant] = isBelow ? [-most, -least] : [least, most], start = isBelow ? -scale.high : scale.low, share = close / distant, equal = distant - close <= distant * 1e-14
    if (close >= 0 && (equal || share < 0.8333) && Math.abs(start) > distant * 1e-6) wrong.push(`${name}: it should begin at zero, for ${least} to ${most}, and runs from ${scale.low} to ${scale.high}`)
    if (close >= 0 && distant - close > distant * 1e-6 && share > 0.8334 && start <= distant * 1e-6) wrong.push(`${name}: it should not begin at zero, for ${least} to ${most}`)
  }
  if (lines.length > 12) wrong.push(`${name}: ${lines.length} lines`)
  if (length >= 150 && lines.length < 3 && limits.least === undefined && limits.most === undefined) wrong.push(`${name}: only ${lines.length} lines on ${Math.round(length)} points`)
  if (length >= 150 && !isPercent && limits.least === undefined && limits.most === undefined && Number.isFinite(span) && most - least > Math.abs(most) * 1e-6 && most / 4 - Math.min(0, least) / 4 < span / 4 * 0.4) wrong.push(`${name}: ${least} to ${most} fills little of ${scale.low} to ${scale.high}`)
  return wrong
}

const stackedKinds: ReadonlySet<string> = new Set(['stacked_column', 'percent_column', 'stacked_bar', 'percent_bar', 'stacked_area', 'percent_area'])
interface Part { readonly from: number; readonly to: number; readonly value: number; readonly silent: boolean }
type Parts = readonly (Part | 'gap' | 'passed')[]
type Told = number | 'gap' | 'passed' | 'silent zero'
function said(v: Cell, { blanks, kind }: Drawing, bars: boolean): Told {
  if (typeof v === 'number') return v
  const failed = v === 'error', stacked = stackedKinds.has(kind)
  if (bars) return blanks !== 'zero' || (failed && !stacked) ? 'gap' : failed ? 'silent zero' : 0
  if (kind.endsWith('area')) return blanks === 'gap' && !stacked ? 'gap' : failed ? 'silent zero' : 0
  return failed || blanks === 'joined' ? 'passed' : blanks === 'zero' ? 0 : 'gap'
}
function errorLabels(d: Drawing, seen: Seen, y: Measured): readonly string[] {
  const told = seen.texts.filter((t) => t.text === '#N/A').length, list = d.kind === 'combo' ? d.series.slice(0, 1) : /(column|bar)$/.test(d.kind) && (!stackedKinds.has(d.kind) || d.blanks === 'zero') ? d.series : [], most = list.flat().filter((v) => v === 'error').length
  const at = most > 0 && stackedKinds.has(d.kind) ? partsOf(d, true).flat().flatMap((p) => (typeof p !== 'string' && p.silent ? [p.to] : [])) : Array.from({ length: most }, () => 0), least = d.values.log === undefined ? at.filter((v) => v >= y.low && v <= y.high).length : 0
  return told > most || told < least ? [`${told} labels say #N/A, and ${most} bars are errors`] : []
}
function partsOf(d: Drawing, bars: boolean): readonly Parts[] {
  const stacked = stackedKinds.has(d.kind), percent = d.kind.startsWith('percent'), out: (Part | 'gap' | 'passed')[][] = d.series.map(() => [])
  for (let row = 0; row < d.rows; row++) {
    const told = d.series.map((s) => said(s[row] ?? null, d, bars)), cells = told.map((v) => (v === 'silent zero' ? 0 : v)), big = Math.max(...cells.map((v) => (typeof v === 'number' ? Math.abs(v) : 0)), 5e-324), whole = percent ? cells.reduce<number>((sum, v) => sum + (typeof v === 'number' ? Math.abs(v) / big : 0), 0) : 1
    if (percent && whole === 0 && d.series.some((s) => s[row] === 0)) {
      for (const series of out) series.push('gap')
      continue
    }
    let up = 0, down = 0
    for (const [i, v] of cells.entries()) {
      if (typeof v === 'string') { out[i]?.push(v); continue }
      const size = percent ? (whole === 0 ? 0 : v / big / whole) : v, below = bars && size < 0, from = !stacked ? 0 : below ? down : up, to = from + size
      if (below) down = to; else up = to
      out[i]?.push({ from, to, value: v, silent: told[i] === 'silent zero' })
    }
  }
  return out
}
const toldOf = (text: DrawnText): number => Number(text.text.replace('v', ''))
const away = (t: DrawnText, at: Place): number => Math.abs(t.x - at.x) + Math.abs(t.y - at.y)
interface Mark { readonly value: number; readonly at: Place; readonly sure: boolean; readonly loose?: number }
function labelFaults(seen: Seen, marks: readonly Mark[], far: (text: DrawnText, at: Place, loose: number) => boolean): readonly string[] {
  const left = seen.texts.filter((t) => /^-?v/.test(t.text)), wrong: string[] = []
  for (const { value, at, sure, loose = 0 } of [...marks.filter((m) => m.sure), ...marks.filter((m) => !m.sure)]) {
    const i = left.reduce((best, t, n) => (Math.abs(toldOf(t) / 2 - value / 2) > Math.abs(value) * 1e-4 || far(t, at, loose) || (best >= 0 && away(t, at) >= away(left[best] ?? t, at)) ? best : n), -1)
    if (i >= 0) left.splice(i, 1); else if (sure) wrong.push(`no label says ${value} at ${Math.round(at.x)}, ${Math.round(at.y)}`)
  }
  return [...wrong, ...left.map((t) => `the label ${t.text} at ${Math.round(t.x)}, ${Math.round(t.y)} has no mark`)]
}

interface Sheet { readonly d: Drawing; readonly seen: Seen; readonly frame: Frame; readonly flat: boolean; readonly scales: readonly (Measured | undefined)[]; readonly along: (row: number) => number; readonly widest: number }
const middle = (at: number, from: number, to: number): boolean => at >= Math.min(from, to) - near && at <= Math.max(from, to) + near
function barFaults({ d, seen, frame, flat, scales, along }: Sheet, only: readonly number[]): { readonly wrong: readonly string[]; readonly marks: readonly Mark[] } {
  const wrong: string[] = [], marks: Mark[] = [], parts = partsOf(d, true), { log } = d.values, slot = (flat ? frame.height : frame.width) / d.rows
  for (const i of only) {
    const scale = scales[i], own = seen.paths.filter((p) => p.fill === colourOf(i)).map((p) => p.box).filter((b) => (flat ? b.width : b.height) > 0.01)
    if (scale === undefined) continue
    const held = (v: number): number => scale.place(Math.min(scale.high, Math.max(scale.low, v))), wanted = (parts[i] ?? []).flatMap((p, row) => { if (typeof p === 'string' || (log !== undefined && p.to <= 0)) return []; const a = log !== undefined && p.from <= 0 ? held(scale.low) : held(p.from), b = held(p.to); return [{ p, row, a, b }] })
    for (const { p, row, a, b } of wanted) {
      const middleOf = along(row), sure = p.to > scale.low && p.to < scale.high && Math.abs(p.to) > scale.high * 1e-9, hidden = Math.abs(a - b) < 0.01
      let across = middleOf, loose = slot / 2
      if (!hidden) {
        const bar = own.find((o) => Math.abs((flat ? o.y + o.height / 2 : o.x + o.width / 2) - middleOf) <= slot / 2 + near && Math.abs((flat ? o.width : o.height) - Math.abs(a - b)) < near && middle(flat ? o.x + o.width / 2 : o.y + o.height / 2, a, b))
        if (bar !== undefined) { across = flat ? bar.y + bar.height / 2 : bar.x + bar.width / 2; loose = 0 }
        if (bar === undefined && Math.abs(a - b) > near) wrong.push(`the bar of ${p.value} in row ${row + 1} of series ${i + 1} should reach from ${a} to ${b}`)
      }
      if (!p.silent && (!hidden || middle(scale.place(p.to), scale.place(scale.low), scale.place(scale.high)))) marks.push({ value: p.value, sure: hidden ? p.value === 0 && log === undefined && scale.low <= p.to && scale.high >= p.to : sure, loose, at: flat ? { x: b, y: across } : { x: across, y: b } })
    }
    const most = wanted.filter(({ a, b }) => Math.abs(a - b) > 0.005).length
    if (own.length > most) wrong.push(`${own.length} bars of series ${i + 1}, and ${most} numbers`)
  }
  return { wrong, marks }
}
const inside = (p: Place, f: Frame, by: number): boolean => p.x >= f.x - by && p.x <= f.x + f.width + by && p.y >= f.y - by && p.y <= f.y + f.height + by
const same = (a: Place, b: Place): boolean => (Math.abs(a.x - b.x) < near && Math.abs(a.y - b.y) < near) || Math.abs(b.y) > 1e5 || Math.abs(b.x) > 1e5
interface Spot extends Place { readonly value: number }
function lineFaults(name: string, { d, seen, frame }: Sheet, i: number, spots: readonly (Spot | 'gap')[]): { readonly wrong: readonly string[]; readonly marks: readonly Mark[] } {
  const wrong: string[] = [], pieces: Spot[][] = [[]], own: readonly DrawnPath[] = seen.paths.filter((p) => p.stroke === colourOf(i) && p.clip !== undefined)
  for (const s of spots) if (s === 'gap') pieces.push([]); else pieces.at(-1)?.push(s)
  const wanted = pieces.filter((p) => p.length > 1), drawn = own.flatMap((p) => corners(p.path))
  if (isLined(d) && (wanted.length !== drawn.length || wanted.some((w, n) => w.length !== drawn[n]?.length || w.some((p, k) => { const at = drawn[n]?.[k]; return at === undefined || !same(at, p) })))) wrong.push(`${name} ${i + 1} goes through ${JSON.stringify(drawn).slice(0, 300)}, and not through ${JSON.stringify(wanted).slice(0, 300)}`)
  const all = pieces.flat(), marks = all.filter((p) => inside(p, frame, edge)).map((p) => ({ value: p.value, at: p, sure: inside(p, frame, -edge) && p !== all.at(-1) })), dots = seen.paths.filter((p) => p.fill === colourOf(i) && p.clip === undefined).map((p) => ({ x: p.box.x + p.box.width / 2, y: p.box.y + p.box.height / 2 }))
  if (d.markers && d.kind !== 'combo' && marks.some((m) => m.sure && !dots.some((dot) => same(dot, m.at)))) wrong.push(`a marker of ${name} ${i + 1} is missing`)
  if (dots.some((dot) => !marks.some((m) => same(dot, m.at)))) wrong.push(`${name} ${i + 1} has a marker where it has no point`)
  return { wrong, marks }
}
function areaFaults({ d, seen, scales, along }: Sheet, i: number): { readonly wrong: readonly string[]; readonly marks: readonly Mark[] } {
  const scale = scales[i], parts = partsOf(d, false)[i] ?? [], runs: { readonly row: number; readonly p: Part }[][] = [[]], wrong: string[] = [], { log } = d.values
  if (scale === undefined) return { wrong, marks: [] }
  for (const [row, p] of parts.entries()) if (p === 'gap' || (typeof p !== 'string' && log !== undefined && p.to <= 0)) runs.push([]); else if (p !== 'passed') runs.at(-1)?.push({ row, p })
  const wanted = runs.filter((r) => r.length > 0), drawn = seen.paths.filter((p) => p.fill === colourOf(i)).flatMap((p) => corners(p.path)), base = scale.place(Math.min(scale.high, Math.max(scale.low, log === undefined ? 0 : scale.low)))
  const marks = wanted.flat().filter(({ p }) => !p.silent).map(({ row, p }) => ({ value: p.value, at: { x: along(row), y: scale.place(p.to) }, sure: p.to > scale.low && p.to < scale.high && Math.abs(scale.place(p.to) - scale.place(Math.max(scale.low, p.from))) > 1 }))
  if (wanted.length !== drawn.length) return { wrong: [`area ${i + 1} has ${drawn.length} pieces, and not ${wanted.length}`], marks }
  for (const [n, run] of wanted.entries()) {
    const path = drawn[n] ?? [], half = path.length / 2
    if (run.length === 1) continue
    if (half !== run.length || run.some(({ row, p }, k) => { const top = path[k], bottom = path[path.length - 1 - k], at = { x: along(row), y: scale.place(p.to) }, low = { x: at.x, y: stackedKinds.has(d.kind) ? (log !== undefined && p.from <= 0 ? base : scale.place(p.from)) : base }; return top === undefined || bottom === undefined || !same(top, at) || !same(bottom, low) })) wrong.push(`area ${i + 1} goes through ${JSON.stringify(path).slice(0, 300)}, and not through ${JSON.stringify(run).slice(0, 200)}`)
  }
  return { wrong, marks }
}
function bubbleFaults({ d, seen, frame, widest }: Sheet, i: number, spots: readonly (Spot | 'gap')[], sizes: readonly number[]): { readonly wrong: readonly string[]; readonly marks: readonly Mark[] } {
  const wrong: string[] = [], most = Math.max(...d.sizes.flat()), shown = spots.flatMap((s, row) => (s === 'gap' || (sizes[row] ?? 0) <= 0 ? [] : [{ s, r: Math.sqrt((sizes[row] ?? 0) / most) * widest }])), drawn = seen.paths.filter((p) => p.fill === colourOf(i))
  for (const { s, r } of shown) if (inside(s, frame, -edge) && !drawn.some(({ box }) => same({ x: box.x + box.width / 2, y: box.y + box.height / 2 }, s) && Math.abs(box.width / 2 - r) < near)) wrong.push(`the bubble ${s.value} of series ${i + 1} is missing or has another size`)
  if (drawn.length > shown.filter(({ s }) => inside(s, frame, edge)).length) wrong.push(`series ${i + 1} has a bubble too many`)
  return { wrong, marks: shown.filter(({ s }) => inside(s, frame, edge)).map(({ s, r }) => ({ value: s.value, at: { x: s.x + r + 2, y: s.y }, sure: inside(s, frame, -edge) })) }
}

function measuredFaults(d: Drawing, seen: Seen, frame: Frame, share: number): { readonly wrong: readonly string[]; readonly measured: boolean } {
  const flat = d.kind.endsWith('bar'), dots = d.kind === 'scatter' || d.kind === 'bubble', areas = d.kind.endsWith('area'), percent = d.kind.startsWith('percent'), wrong: string[] = [], bottom = frame.y + frame.height, right = frame.x + frame.width
  const yAxis = readAxis(seen, 'y', !flat), xAxis = readAxis(seen, 'x', false), zAxis = readAxis(seen, 'z', true), y = measure(yAxis, d.values, flat ? frame.x : frame.y, flat ? right : bottom), x = measure(xAxis, d.across, frame.x, right), z = measure(zAxis, {}, frame.y, bottom)
  if (y === undefined || (dots && x === undefined) || (d.kind === 'combo' && d.second && z === undefined)) return { wrong, measured: false }
  const bars = d.kind === 'column' || d.kind === 'bar' || /_(column|bar)$/.test(d.kind), parts = partsOf(d, bars), fits = (log: number | undefined) => (v: number): boolean => log === undefined || v > 0
  const along = (row: number): number => { const at = (row + 0.5) / d.rows, turned = d.turnedRound ? 1 - at : at; return flat ? bottom - turned * frame.height : frame.x + turned * frame.width }
  const scales = d.series.map((_, i) => (d.kind === 'combo' && i === 1 && d.second ? z : y)), sheet: Sheet = { d, seen, frame, flat, scales, along, widest: Math.min(frame.width, frame.height) / 8 * share / 100 }, reach = (some: readonly Parts[]): readonly number[] => some.flat().flatMap((p) => (typeof p === 'string' ? [] : [p.to])).filter(fits(d.values.log))
  if (dots) {
    const points = d.series.map((s, i) => s.map((cell, row) => { const v = said(cell, d, false); return { v: v === 'silent zero' ? 0 : v, x: d.x[i]?.[row] ?? 0, row } })), kept = points.flat().filter((p) => typeof p.v === 'number')
    wrong.push(...axisFaults('y', yAxis, d.values, kept.flatMap((p) => (typeof p.v === 'number' ? [p.v] : [])).filter(fits(d.values.log)), y, frame.height, false), ...axisFaults('x', xAxis, d.across, kept.map((p) => p.x).filter(fits(d.across.log)), x ?? y, 0, false))
    const all = points.map((list, i) => { const spots = list.flatMap((p): readonly (Spot | 'gap')[] => (p.v === 'passed' ? (d.kind === 'bubble' ? ['gap'] : []) : p.v === 'gap' || !fits(d.values.log)(p.v) || !fits(d.across.log)(p.x) ? ['gap'] : [{ x: (x ?? y).place(p.x), y: y.place(p.v), value: p.v}])); return d.kind === 'bubble' ? bubbleFaults(sheet, i, spots, d.sizes[i] ?? []) : lineFaults('series', sheet, i, spots) })
    const begins = { ...seen, texts: seen.texts.map((t) => ({ ...t, x: t.x - t.width / 2 })) }, far = (t: DrawnText, at: Place): boolean => Math.abs(t.y - low - at.y) > 3 || Math.abs(t.x - at.x) > 1, aside = d.kind === 'bubble' ? 0 : d.markers ? 8 : 5
    return { wrong: [...wrong, ...all.flatMap((a) => a.wrong), ...labelFaults(begins, all.flatMap((a) => a.marks).map((m) => ({ ...m, at: { ...m.at, x: m.at.x + aside } })), far)], measured: true }
  }
  const lineAt = (i: number): readonly (Spot | 'gap')[] => (partsOf(d, false)[i] ?? []).flatMap((p, row): readonly (Spot | 'gap')[] => (p === 'passed' ? [] : p === 'gap' || ((i === 0 || !d.second || d.kind !== 'combo') && !fits(d.values.log)(p.to)) ? ['gap'] : [{ x: d.kind === 'combo' && d.second ? frame.x + (row + 0.5) / d.rows * frame.width : along(row), y: (scales[i] ?? y).place(p.to), value: p.value}]))
  if (d.kind === 'combo') {
    const first = partsOf(d, true).slice(0, 1), second = partsOf(d, false).slice(1), column = barFaults(sheet, [0]), line = lineFaults('line', sheet, 1, lineAt(1))
    wrong.push(...axisFaults('y', yAxis, d.values, [...reach(first), ...(d.second ? [] : reach(second))], y, frame.height, false), ...(z === undefined || !d.second ? [] : axisFaults('z', zAxis, {}, second.flat().flatMap((p) => (typeof p === 'string' ? [] : [p.to])), z, frame.height, false)), ...column.wrong, ...line.wrong)
    return { wrong: [...wrong, ...labelFaults(seen, [...column.marks, ...line.marks], (t, at) => Math.abs(t.x - at.x) > t.width / 2 + 10)], measured: true }
  }
  wrong.push(...axisFaults('y', yAxis, d.values, reach(parts), y, flat ? frame.width / 3 : frame.height, percent))
  wrong.push(...errorLabels(d, seen, y))
  const all = d.series.map((_, i) => (bars ? barFaults(sheet, [i]) : areas ? areaFaults(sheet, i) : lineFaults('line', sheet, i, lineAt(i))))
  const far = (t: DrawnText, at: Place, loose: number): boolean => (flat ? Math.abs(t.y - low - at.y) > loose + 1.5 : bars ? Math.abs(t.x - at.x) > loose + 1.5 : areas ? Math.abs(t.x - at.x) > 1.5 : (Math.abs(t.y - low - at.y) < 3 ? t.x <= at.x || t.x - at.x >= t.width / 2 + 8.5 : Math.abs(t.y - at.y) > 12 || Math.abs(t.x - at.x) > t.width / 2 + 1))
  return { wrong: [...wrong, ...all.flatMap((a) => a.wrong), ...((flat ? frame.height : frame.width) / d.rows < 5 ? [] : labelFaults(seen, all.flatMap((a) => a.marks), far))], measured: true }
}

function betweenLines(seen: Seen): Frame | undefined {
  const level = seen.paths.find((p) => p.stroke === grids.y)?.box, upright = seen.paths.find((p) => p.stroke === grids.x)?.box
  return level === undefined || upright === undefined ? undefined : { x: level.x, width: level.width, y: upright.y, height: upright.height }
}
export function prove(seed: number, fonts: FontBook, change?: Partial<Drawing>): Proof {
  const d = { ...randomDrawing(seed), ...change }, chart = chartFor(d), about = JSON.stringify(d), whole = { x: 0, y: 0, width: d.width, height: d.height }
  if (typeof chart === 'string') return { seed, said: about, wrong: quiet.has(chart.split(':')[0] ?? '') || chart.startsWith('invalid: A growth arrow needs') ? [] : [`refused: ${chart}`], refused: chart, measured: false }
  const { instructions } = drawChart(chart, whole, fonts, plainTheme()), seen = seenIn(instructions), wrong: string[] = []
  if (!seen.numbers.every((n) => Number.isFinite(n) && Math.abs(n) < 1e10)) wrong.push(`a coordinate is ${String(seen.numbers.find((n) => !Number.isFinite(n) || Math.abs(n) >= 1e10))}`)
  const room = 60, loose = seen.paths.find((p) => p.clip === undefined && !(inside(p.box, whole, room) && inside({ x: p.box.x + p.box.width, y: p.box.y + p.box.height }, whole, room)))
  if (loose !== undefined && wrong.length === 0) wrong.push(`drawn outside the chart, and not cut off: ${loose.path.slice(0, 200)}`)
  const isBubble = d.kind === 'bubble', clip = seen.paths.find((p) => p.clip !== undefined)?.clip, frame = isBubble || d.kind === 'scatter' ? betweenLines(seen) : clip === undefined ? undefined : { x: clip.x + 1, y: clip.y + 1, width: clip.width - 2, height: clip.height - 2 }
  if (clip !== undefined && !isBubble && !(inside(clip, whole, 10) && inside({ x: clip.x + clip.width, y: clip.y + clip.height }, whole, 10))) wrong.push(`the plot stands outside the chart: ${JSON.stringify(clip)}`)
  const solid = /(column|bar|area)$/.test(d.kind), own = new Set(d.series.map((_, i) => colourOf(i)))
  if (hasOwnColours(d) && seen.paths.some((p) => p.clip === undefined && (own.has(p.fill === undefined ? p.stroke ?? '' : '') || (solid && own.has(p.fill ?? ''))))) wrong.push('a line, a bar or an area is not cut off at the edge of the plot')
  const closer = wrong.length > 0 || frame === undefined || !hasOwnColours(d) ? { wrong: [], measured: false } : measuredFaults(d, seen, frame, chart.spec.plot.kind === 'dots' ? chart.spec.plot.scale ?? 100 : 100)
  return { seed, said: about, wrong: [...wrong, ...closer.wrong], refused: undefined, measured: closer.measured }
}
