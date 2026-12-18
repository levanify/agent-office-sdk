import { attribute, child, childrenOf, elementsOf, textOf, type Element } from '@office/ooxml'
import { numberIn } from './assembled.ts'
import { limits } from './chart-rules.data.ts'
import type { Data, KeptBeside, Name, RowLabels, Value } from './chart-spec.ts'

export class Doubts {
  readonly #all: string[] = []
  add(reason: string): undefined { this.#all.push(reason); return undefined }
  get first(): string | undefined { return this.#all[0] }
}
interface Points { readonly values: readonly Value[]; readonly formats: readonly (readonly [number, string])[] }
function pointsIn(cache: Element | undefined, read: (text: string) => Value, doubts: Doubts, counted = numberIn(cache, 'c:ptCount')): Points {
  const points = childrenOf(cache, 'c:pt'), last = points.reduce((most, p) => Math.max(most, Number(attribute(p, 'idx')) + 1), 0), count = counted ?? last
  if (!Number.isInteger(count) || count < 0 || count > limits.points || last > count) { doubts.add('The saved numbers do not match the count beside them'); return { values: [], formats: [] } }
  const values = Array.from({ length: count }, (): Value => null), formats: (readonly [number, string])[] = []
  for (const p of points) {
    const index = Number(p.attributes['idx']), code = p.attributes['formatCode'], [only] = p.children, v = p.children.length === 1 && typeof only === 'object' && only.name === 'c:v' ? only : child(p, 'c:v'), [text] = v?.children ?? []
    values[index] = read(v?.children.length === 1 && typeof text === 'string' ? text : textOf(v))
    if (code !== undefined) formats.push([index, code])
  }
  return { values, formats: formats.sort(([a], [b]) => a - b) }
}
const asNumber = (text: string): Value => { const n = Number(text); return text.trim() === '' ? null : Number.isFinite(n) ? n : text }
const asText = (text: string): Value => text

const besideOf = (from: string | undefined, reference: Element | undefined, cache: Element | undefined): { readonly kept?: KeptBeside } => {
  const inReference = childrenOf(reference, 'c:extLst'), inCache = childrenOf(cache, 'c:extLst')
  return inReference.length + inCache.length === 0 ? {} : { kept: { from, inReference, inCache } }
}
const source = (parent: Element, reference: string, cache: string, literal: string): { readonly from: string | undefined; readonly cache: Element | undefined; readonly beside: { readonly kept?: KeptBeside } } | undefined => {
  const ref = child(parent, reference), own = child(parent, literal)
  if (ref === undefined) return own === undefined ? undefined : { from: undefined, cache: own, beside: besideOf(undefined, undefined, own) }
  const from = textOf(child(ref, 'c:f')), saved = child(ref, cache)
  return { from, cache: saved, beside: besideOf(from, ref, saved) }
}
export function readNumbers(parent: Element | undefined, doubts: Doubts): Data | undefined {
  const found = parent === undefined ? undefined : source(parent, 'c:numRef', 'c:numCache', 'c:numLit')
  if (found === undefined) return undefined
  const { values, formats } = pointsIn(found.cache, asNumber, doubts), format = child(found.cache, 'c:formatCode')
  return { values, from: found.from, format: format === undefined || textOf(format) === '' ? 'General' : textOf(format), formats: formats.length === 0 ? undefined : formats, ...found.beside }
}
export function readTexts(parent: Element | undefined, doubts: Doubts): Data | undefined {
  const found = parent === undefined ? undefined : source(parent, 'c:strRef', 'c:strCache', 'c:strLit')
  return found === undefined ? undefined : { values: pointsIn(found.cache, asText, doubts).values, from: found.from, ...found.beside }
}
export function readLabels(cat: Element | undefined, doubts: Doubts): { readonly labels: RowLabels; readonly kept?: KeptBeside | undefined } {
  const levels = child(cat, 'c:multiLvlStrRef')
  if (levels !== undefined) {
    const cache = child(levels, 'c:multiLvlStrCache'), count = numberIn(cache, 'c:ptCount') ?? 0
    const all = childrenOf(cache, 'c:lvl').map((lvl) => pointsIn(lvl, asText, doubts, count).values)
    const from = textOf(child(levels, 'c:f'))
    return { labels: { kind: 'levels', levels: all.length === 0 ? [[]] : all, from }, ...besideOf(from, levels, cache) }
  }
  const numbers = readNumbers(cat, doubts), texts = numbers === undefined ? readTexts(cat, doubts) : undefined
  if (numbers !== undefined) return { labels: { kind: 'numbers', levels: [numbers.values], from: numbers.from, format: numbers.format, formats: numbers.formats }, kept: numbers.kept }
  return texts === undefined ? { labels: { kind: 'none', levels: [] } } : { labels: { kind: 'text', levels: [texts.values], from: texts.from }, kept: texts.kept }
}
export function readName(tx: Element | undefined): Name | undefined {
  if (tx === undefined) return undefined
  const ref = child(tx, 'c:strRef')
  if (ref === undefined) return { text: textOf(child(tx, 'c:v')) }
  const from = textOf(child(ref, 'c:f')), cache = child(ref, 'c:strCache')
  return { text: childrenOf(cache, 'c:pt').map((p) => textOf(child(p, 'c:v'))).join(' '), from, ...besideOf(from, ref, cache) }
}
export const cellsReadIn = (pieces: readonly Element[]): readonly string[] => pieces.flatMap((e) => (/^c\d*:(?:f|sqref)$/.test(e.name) && textOf(e) !== '' ? [textOf(e)] : cellsReadIn(elementsOf(e))))
export const readsCells = (pieces: readonly Element[]): boolean => cellsReadIn(pieces).length > 0
