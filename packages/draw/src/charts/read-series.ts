import { child, childrenOf, wrongNumber, type Element } from '@office/ooxml'
import { isOn, numberIn, others, valueOf } from './assembled.ts'
import type { Dots, Line, PointStyle, RowLabels } from './chart-spec.ts'
import { putExtension } from './extensions.ts'
import { limits, uris } from './chart-rules.data.ts'
import { readCellTexts, readSeriesLabels } from './read-labels.ts'
import { readLabels, readName, readNumbers, readTexts, type Doubts } from './read-data.ts'
import { labelData } from './write-data.ts'

export interface RawSeries { readonly e: Element; readonly number: number; readonly order: number }
export function rawSeries(group: Element, doubts: Doubts): readonly RawSeries[] {
  return childrenOf(group, 'c:ser').map((e) => {
    const number = numberIn(e, 'c:idx'), idx = child(e, 'c:idx')
    if (number === undefined || (idx !== undefined && wrongNumber(idx) !== undefined)) doubts.add('A series has no number')
    return { e, number: number ?? -1, order: numberIn(e, 'c:order') ?? number ?? 0 }
  }).sort((a, b) => a.order - b.order)
}
const taken = ['c:idx', 'c:order', 'c:tx', 'c:spPr', 'c:marker', 'c:dPt', 'c:dLbls', 'c:cat', 'c:val', 'c:xVal', 'c:yVal', 'c:bubbleSize', 'c:smooth'] as const
function common(raw: RawSeries, keys: readonly number[], shared: Element | undefined): Omit<Line, 'values' | 'ownLabels'> {
  const { e, number } = raw, said = readCellTexts(child(e, 'c:extLst')), texts = said === undefined || said.texts.length <= keys.length ? said : { ...said, texts: said.texts.slice(0, keys.length) }, own = child(e, 'c:dLbls') ?? shared
  const labels = own === undefined ? undefined : readSeriesLabels(own, number, keys, texts), rest = others(e, ...taken)
  return {
    number, name: readName(child(e, 'c:tx')), look: child(e, 'c:spPr'), marker: child(e, 'c:marker'), smooth: isOn(e, 'c:smooth') ?? false,
    points: childrenOf(e, 'c:dPt').flatMap((p): readonly PointStyle[] => { const key = keys[numberIn(p, 'c:idx') ?? -1]; return key === undefined ? [] : [{ key, parts: others(p, 'c:idx') }] }),
    labels, kept: labels?.cells === undefined ? rest : putExtension(putExtension(rest, uris.labelRange, undefined), uris.ours, undefined),
  }
}
export function readLine(raw: RawSeries, keys: readonly number[], labels: RowLabels, shared: Element | undefined, doubts: Doubts): Line {
  const values = readNumbers(child(raw.e, 'c:val'), doubts), cat = child(raw.e, 'c:cat')
  if (values === undefined) doubts.add('A series has no numbers')
  const said = cat === undefined ? undefined : readLabels(cat, doubts), own = said?.labels, same = own === undefined || (own.from !== undefined && own.from === labels.from) || JSON.stringify(labelData(own, own.from)) === JSON.stringify(labelData(labels, labels.from))
  return { ...common(raw, keys, shared), values: values ?? { values: [] }, ownLabels: same ? undefined : cat, besideLabels: same ? said?.kept : undefined }
}
export function readDots(raw: RawSeries, keys: readonly number[], shared: Element | undefined, doubts: Doubts): Dots {
  const y = readNumbers(child(raw.e, 'c:yVal'), doubts), size = readNumbers(child(raw.e, 'c:bubbleSize'), doubts), across = child(raw.e, 'c:xVal')
  const x = readNumbers(across, doubts) ?? readTexts(across, doubts)
  if (y === undefined) doubts.add('A series has no numbers')
  return { ...common(raw, keys, shared), keys, x: x ?? { values: [] }, y: y ?? { values: [] }, size }
}
export const pointCount = (e: Element, doubts: Doubts): number => {
  const datas = [readNumbers(child(e, 'c:val'), doubts), readNumbers(child(e, 'c:yVal'), doubts), readNumbers(child(e, 'c:xVal'), doubts) ?? readTexts(child(e, 'c:xVal'), doubts), readNumbers(child(e, 'c:bubbleSize'), doubts)]
  const saved = datas.reduce((most, d) => Math.max(most, d?.values.length ?? 0), 0)
  return saved > 0 ? saved : styledPoints(e)
}
export function styledPoints(e: Element): number {
  const marks = [...childrenOf(e, 'c:dPt'), ...childrenOf(child(e, 'c:dLbls'), 'c:dLbl')].map((p) => Number(valueOf(p, 'c:idx') ?? -1) + 1), texts = readCellTexts(child(e, 'c:extLst'))?.texts.length ?? 0
  return marks.reduce((most, n) => (Number.isInteger(n) && n <= limits.points ? Math.max(most, n) : most), texts)
}
