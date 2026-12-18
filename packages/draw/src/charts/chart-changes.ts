import { KeptXml, UserText, listOf, record } from '@office/core'
import { attribute, child, elementsOf, readXml, withChildren, writeXml, type Element } from '@office/ooxml'
import type { z } from 'zod'
import { orderOf } from './assembled.ts'
import { base64, fromBase64 } from './base64.ts'
import { Packed, type ChartFiles } from './chart-files.ts'
import { unnamedPrefix } from './extensions.ts'
import { kindRules } from './chart-rules.data.ts'
import { byPlace, byRow, marksGone, rowsIn, type RowsOfSeries } from './marks-by-row.ts'

const Piece = record({ at: UserText, xml: KeptXml.optional() })
type Piece = z.infer<typeof Piece>
export const ChartChange = record({ xml: listOf(Piece), workbook: Packed.optional(), overlay: KeptXml.optional(), gone: listOf(UserText) })
export type ChartChange = z.infer<typeof ChartChange>

const whole = 'chart'
const seriesOrder = (group: string): string | undefined => Object.values(kindRules).find((rule) => rule.element === group)?.series
const axes: ReadonlySet<string> = new Set(['c:catAx', 'c:dateAx', 'c:valAx']), numbered: ReadonlySet<string> = new Set(['c:dPt', 'c:dLbl', 'c:legendEntry', 'c:ser'])
const opened = (name: string): boolean => name === 'c:chartSpace' || name === 'c:chart' || name === 'c:plotArea' || name === 'c:ser' || name === 'c:dLbls' || axes.has(name) || seriesOrder(name) !== undefined
const fixed = (name: string): boolean => name === 'c:chart' || name === 'c:plotArea' || name === 'c:ser' || axes.has(name) || seriesOrder(name) !== undefined

interface Keyed { readonly key: string; readonly e: Element }
function keyed(parent: Element): readonly Keyed[] {
  const seen = new Map<string, number>()
  return elementsOf(parent).map((e) => {
    const own = numbered.has(e.name) ? attribute(child(e, 'c:idx'), 'val') : axes.has(e.name) ? attribute(child(e, 'c:axId'), 'val') : undefined, name = own === undefined ? e.name : `${e.name}:${own}`, times = seen.get(name) ?? 0
    seen.set(name, times + 1)
    return { e, key: times === 0 ? name : `${name}:again${times}` }
  })
}
const text = (e: Element): KeptXml => KeptXml.parse(writeXml(e, false))
function alike(a: Element, b: Element): boolean {
  if (a === b) return true
  const names = Object.keys(a.attributes)
  return a.name === b.name && a.children.length === b.children.length && names.length === Object.keys(b.attributes).length && names.every((n) => a.attributes[n] === b.attributes[n])
    && a.children.every((c, i) => { const d = b.children[i]; return typeof c === 'string' || typeof d === 'string' || d === undefined ? c === d : alike(c, d) })
}
const same = (a: Element, b: Element): boolean => alike(a, b) || writeXml(a, false) === writeXml(b, false)
const isPrefix = (name: string): boolean => name.startsWith('xmlns:')
const sameRoot = (a: Element, b: Element): boolean => a.name === b.name && [...new Set([...Object.keys(a.attributes), ...Object.keys(b.attributes)])].every((n) => a.attributes[n] === b.attributes[n] || (isPrefix(n) && (a.attributes[n] === undefined || b.attributes[n] === undefined)))
const sameOpening = (a: Element, b: Element): boolean => same(withChildren(a, []), withChildren(b, []))

function* differences(before: Element, after: Element, at: string): Generator<Piece | typeof whole> {
  const was = new Map(keyed(before).map((k) => [k.key, k.e])), is = new Map(keyed(after).map((k) => [k.key, k.e]))
  for (const [key, e] of was) if (!is.has(key)) yield fixed(e.name) ? whole : { at: UserText.parse(`${at}${key}`) }
  for (const [key, e] of is) {
    const old = was.get(key), place = `${at}${key}`
    if (old === undefined) yield fixed(e.name) ? whole : { at: UserText.parse(place), xml: text(e) }
    else if (opened(e.name) && sameOpening(old, e)) yield* differences(old, e, `${place}/`)
    else if (!same(old, e)) yield { at: UserText.parse(place), xml: text(e) }
  }
}
const wholeChart = (e: Element): readonly Piece[] => [{ at: UserText.parse(whole), xml: text(e) }]
function piecesBetween(before: Element, after: Element): readonly Piece[] {
  if (!sameRoot(before, after)) return wholeChart(after)
  const found: Piece[] = []
  for (const piece of differences(before, after, '')) { if (piece === whole || (piece.xml !== undefined && unnamedPrefix(readXml(piece.xml), before) !== undefined)) return wholeChart(after); found.push(piece) }
  return same({ ...withPieces(before, found), attributes: after.attributes }, after) ? found : wholeChart(after)
}

const rankIn = (parent: string, group: string | undefined): readonly string[] => orderOf(parent === 'c:ser' ? seriesOrder(group ?? '') ?? 'bar series' : parent)
const numberOf = (e: Element): number => Number(attribute(child(e, 'c:idx'), 'val') ?? 0)
function placed(parent: Element, next: Element, group: string | undefined): Element {
  const order = parent.name === 'c:plotArea' ? ['c:layout', 'c:dTable', 'c:spPr', 'c:extLst'] : rankIn(parent.name, group), rank = (e: Element): number => order.indexOf(e.name), all = elementsOf(parent)
  const before = all.findIndex((e) => rank(e) > rank(next) || (e.name === next.name && numberOf(e) > numberOf(next))), at = before < 0 ? all.length : before
  return withChildren(parent, parent.name === 'c:plotArea' && next.name === 'c:layout' ? [next, ...all] : [...all.slice(0, at), next, ...all.slice(at)])
}
function withPiece(tree: Element, path: readonly string[], next: Element | undefined, group?: string): Element {
  const [key = '', ...rest] = path, found = keyed(tree).find((k) => k.key === key)?.e
  if (found === undefined) return rest.length > 0 || next === undefined ? tree : placed(tree, next, group)
  const changed = rest.length > 0 ? withPiece(found, rest, next, seriesOrder(tree.name) !== undefined ? tree.name : undefined) : next
  return withChildren(tree, elementsOf(tree).flatMap((e) => (e === found ? (changed === undefined ? [] : [changed]) : [e])))
}
function withPieces(tree: Element, pieces: readonly Piece[]): Element {
  return pieces.reduce((e, piece) => {
    const next = piece.xml === undefined ? undefined : readXml(piece.xml)
    return piece.at === whole ? next ?? e : withPiece(e, piece.at.split('/'), next)
  }, tree)
}

const sameBytes = (a: Uint8Array | undefined, b: Uint8Array | undefined): boolean => a === b || (a !== undefined && b !== undefined && a.length === b.length && a.every((n, i) => n === b[i]))
const sameTree = (a: Element | undefined, b: Element | undefined): boolean => a === b || (a !== undefined && b !== undefined && same(a, b))
const named = (before: Element, after: Element): readonly Piece[] => (before === after ? [] : piecesBetween(byRow(before, rowsIn(before)), byRow(after, rowsIn(after))))
export function changeBetween(before: ChartFiles, after: ChartFiles): ChartChange {
  const workbook = !sameBytes(before.workbook, after.workbook), overlay = !sameTree(before.overlay, after.overlay)
  return {
    xml: named(before.xml, after.xml), gone: [...(workbook && after.workbook === undefined ? ['workbook'] : []), ...(overlay && after.overlay === undefined ? ['overlay'] : [])].map((name) => UserText.parse(name)),
    ...(workbook && after.workbook !== undefined ? { workbook: Packed.parse(base64(after.workbook)) } : {}), ...(overlay && after.overlay !== undefined ? { overlay: text(after.overlay) } : {}),
  }
}
const pieced = (tree: Element, pieces: readonly Piece[]): { readonly tree: Element; readonly rows: RowsOfSeries } => { const rows = rowsIn(tree); return { tree: withPieces(byRow(tree, rows), pieces), rows } }
function placedAgain(tree: Element, pieces: readonly Piece[]): Element {
  if (pieces.length === 0) return tree
  const next = pieced(tree, pieces)
  return byPlace(next.tree, next.rows)
}
const seriesIn = (at: string): string | undefined => at.split('/').find((part) => part.startsWith('c:ser:'))?.slice('c:ser:'.length)
export function marksLostRow(files: ChartFiles, change: ChartChange): boolean {
  const put = change.xml.flatMap((p) => { const series = seriesIn(p.at); return series === undefined || p.xml === undefined || !/\/c:(?:dPt|dLbls?)\b/.test(p.at) ? [] : [{ series, xml: p.xml }] })
  if (put.length === 0) return false
  const { tree } = pieced(files.xml, change.xml)
  return put.some((p) => marksGone(tree, p.series, readXml(p.xml)))
}
export function withChange(files: ChartFiles, change: ChartChange): ChartFiles {
  const gone = new Set<string>(change.gone)
  return {
    ...files, xml: placedAgain(files.xml, change.xml), workbook: change.workbook !== undefined ? fromBase64(change.workbook) : gone.has('workbook') ? undefined : files.workbook,
    overlay: change.overlay !== undefined ? readXml(change.overlay) : gone.has('overlay') ? undefined : files.overlay,
  }
}
export const isNothing = (change: ChartChange): boolean => change.xml.length === 0 && change.gone.length === 0 && change.workbook === undefined && change.overlay === undefined
export interface Reach { readonly at: string; readonly what: 'content' | 'format' }
const content = /(^|\/)c:(title|tx|cat|val|xVal|yVal|bubbleSize|idx|order|externalData)$/
export function reachOf(change: ChartChange): readonly Reach[] {
  const pieces = change.xml.flatMap((p): readonly Reach[] => (p.at === whole ? [{ at: '', what: 'content' }, { at: '', what: 'format' }] : [{ at: p.at, what: content.test(p.at) ? 'content' : 'format' }]))
  return [...pieces, ...(change.workbook === undefined && !change.gone.includes(UserText.parse('workbook')) ? [] : [{ at: 'workbook', what: 'content' } as const]), ...(change.overlay === undefined && !change.gone.includes(UserText.parse('overlay')) ? [] : [{ at: 'overlay', what: 'content' } as const])]
}
