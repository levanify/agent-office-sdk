import { child, elementsOf, numberAt, type Element } from '@office/ooxml'
import type { Instruction, Stroke } from '../model/drawing.ts'
import { headKinds, withHeads, type Head, type HeadSize } from './arrow-heads.ts'
import { dashLengths } from './fills.ts'

export interface LineForm { readonly width: number; readonly dash: string; readonly ownDash: readonly number[] | undefined; readonly cap: 'butt' | 'round' | 'square'; readonly join: 'miter' | 'round' | 'bevel'; readonly start: Head | undefined; readonly end: Head | undefined; readonly notes: readonly string[] }
export interface LineInk { readonly colour: string; readonly opacity: number }
const sizes: readonly HeadSize[] = ['sm', 'med', 'lg']
const compounds: ReadonlyMap<string, string> = new Map([['dbl', 'A double line'], ['thickThin', 'A thick and thin line'], ['thinThick', 'A thin and thick line'], ['tri', 'A triple line']])
function headOf(e: Element | undefined): Head | undefined {
  const kind = headKinds.find((k) => k === e?.attributes['type']), size = (name: string): HeadSize => sizes.find((s) => s === e?.attributes[name]) ?? 'med'
  return kind === undefined || kind === 'none' ? undefined : { kind, width: size('w'), length: size('len') }
}
export function readLineForm(e: Element | undefined, usual = 0.75): LineForm {
  const compound = compounds.get(e?.attributes['cmpd'] ?? ''), custom = child(e, 'a:custDash'), cap = e?.attributes['cap']
  return {
    width: (numberAt(e, 'w') ?? usual * 12_700) / 12_700, dash: child(e, 'a:prstDash')?.attributes['val'] ?? 'solid', ownDash: custom === undefined ? undefined : elementsOf(custom).flatMap((d) => [(numberAt(d, 'd') ?? 0) / 100_000, (numberAt(d, 'sp') ?? 0) / 100_000]),
    cap: cap === 'rnd' ? 'round' : cap === 'sq' ? 'square' : 'butt', join: child(e, 'a:miter') !== undefined ? 'miter' : child(e, 'a:bevel') !== undefined ? 'bevel' : 'round', start: headOf(child(e, 'a:headEnd')), end: headOf(child(e, 'a:tailEnd')),
    notes: compound === undefined ? [] : [`${compound} is drawn as one line`],
  }
}
export function strokeOf({ width, dash, ownDash, cap, join }: LineForm, { colour, opacity }: LineInk): Stroke {
  const thick = Math.max(width, 0.25), dashes = ownDash === undefined ? dashLengths(dash, thick) : ownDash.length === 0 ? undefined : ownDash.map((n) => n * thick)
  return { colour, width: thick, cap, join, ...(dashes === undefined ? {} : { dash: dashes }), ...(opacity === 1 ? {} : { opacity }) }
}
export function drawnLine(path: string, stroke: Stroke, { start, end }: Pick<LineForm, 'start' | 'end'>, owned: { readonly of?: string } = {}): readonly Instruction[] {
  const line = withHeads(path, stroke.width, start, end), { colour, opacity } = stroke
  return [{ kind: 'path', path: line.path, stroke, ...owned }, ...line.heads.map((head): Instruction => ({ kind: 'path', path: head.path, ...(head.filled ? { fill: { kind: 'solid', colour, ...(opacity === undefined ? {} : { opacity }) } } : { stroke: { ...stroke, dash: [] } }), ...owned }))]
}
