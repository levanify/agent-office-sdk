import { child, elementsOf, everyElement, withChildren, type Element, type Node } from '@office/ooxml'
import { drop } from './tree.ts'

export type ChangeKind = 'insert' | 'delete' | 'move-from' | 'move-to' | 'format'
export type Verdict = 'accept' | 'reject' | undefined
export type Judge = (change: Element, kind: ChangeKind) => Verdict

const runKinds: ReadonlyMap<string, ChangeKind> = new Map<string, ChangeKind>([['w:ins', 'insert'], ['w:del', 'delete'], ['w:moveFrom', 'move-from'], ['w:moveTo', 'move-to']])
const formats: ReadonlySet<string> = new Set(['w:rPrChange', 'w:pPrChange', 'w:tblPrChange', 'w:trPrChange', 'w:tcPrChange', 'w:sectPrChange', 'w:tblGridChange', 'w:tblPrExChange', 'w:numberingChange'])
const cellKinds: ReadonlyMap<string, ChangeKind> = new Map<string, ChangeKind>([['w:cellIns', 'insert'], ['w:cellDel', 'delete'], ['w:cellMerge', 'format']])
const ranges: ReadonlySet<string> = new Set(['w:moveFromRangeStart', 'w:moveFromRangeEnd', 'w:moveToRangeStart', 'w:moveToRangeEnd'])
const added = (kind: ChangeKind): boolean => kind === 'insert' || kind === 'move-to'
export const kindOfChange = (e: Element): ChangeKind | undefined => runKinds.get(e.name) ?? cellKinds.get(e.name) ?? (formats.has(e.name) ? 'format' : undefined)

export function* changesIn(e: Element): Generator<Element> {
  for (const c of elementsOf(e)) { if (kindOfChange(c) !== undefined) yield c; yield* changesIn(c) }
}
export const hasChanges = (e: Element): boolean => !changesIn(e).next().done
export const textOfChange = (e: Element): string => [...everyElement(e)].map((x) => (x.name === 'w:t' || x.name === 'w:delText' ? x.children.filter((c) => typeof c === 'string').join('') : x.name === 'w:tab' ? '\t' : '')).join('')

const undeleted = (e: Element): Element => {
  const name = e.name === 'w:delText' ? 'w:t' : e.name === 'w:delInstrText' ? 'w:instrText' : e.name
  return { ...e, name, children: e.children.map((c) => (typeof c === 'string' ? c : undeleted(c))) }
}
export const asDeleted = (e: Element): Element => {
  const name = e.name === 'w:t' ? 'w:delText' : e.name === 'w:instrText' ? 'w:delInstrText' : e.name
  return { ...e, name, children: e.children.map((c) => (typeof c === 'string' ? c : asDeleted(c))) }
}
function markOfParagraph(p: Element, judge: Judge): { readonly change: Element; readonly goes: boolean } | undefined {
  const mark = child(child(p, 'w:pPr'), 'w:rPr')
  for (const c of mark === undefined ? [] : elementsOf(mark)) {
    const kind = runKinds.get(c.name), verdict = kind === undefined ? undefined : judge(c, kind)
    if (kind !== undefined && verdict !== undefined) return { change: c, goes: added(kind) === (verdict === 'reject') }
  }
  return undefined
}
const empty = (p: Element): boolean => elementsOf(p).every((c) => c.name === 'w:pPr' || c.name === 'w:proofErr' || ranges.has(c.name) || (c.name.startsWith('w:comment') && c.name !== 'w:commentReference'))

export function settledBlocks(children: readonly Node[], judge: Judge): readonly Node[] {
  const out: Node[] = []
  let joining: Element | undefined
  for (const c of children) {
    if (typeof c === 'string') { out.push(c); continue }
    if (c.name === 'w:p') {
      const mark = markOfParagraph(c, judge), [done] = settled(c, judge)
      if (done === undefined) continue
      const whole: Element = joining === undefined ? done : withChildren(done, [...elementsOf(done).filter((x) => x.name === 'w:pPr'), ...elementsOf(joining).filter((x) => x.name !== 'w:pPr'), ...elementsOf(done).filter((x) => x.name !== 'w:pPr')])
      joining = undefined
      if (mark?.goes === true) { if (!empty(whole)) joining = whole; continue }
      out.push(whole)
      continue
    }
    if (joining !== undefined && (c.name === 'w:tbl' || c.name === 'w:sectPr')) { out.push(joining); joining = undefined }
    out.push(...settled(c, judge))
  }
  if (joining !== undefined) out.push(joining)
  return out
}

export function settled(e: Element, judge: Judge): readonly Element[] {
  const kind = runKinds.get(e.name)
  if (kind !== undefined && e.children.length > 0) {
    const verdict = judge(e, kind), inside = elementsOf(e).flatMap((c) => settled(c, judge))
    if (verdict === undefined) return [withChildren(e, inside)]
    if (added(kind) === (verdict === 'reject')) return []
    return added(kind) ? inside : inside.map(undeleted)
  }
  if (e.name === 'w:tr') {
    const own = child(e, 'w:trPr'), change = own === undefined ? undefined : elementsOf(own).find((c) => runKinds.has(c.name)), is = change === undefined ? undefined : runKinds.get(change.name), verdict = change === undefined || is === undefined ? undefined : judge(change, is)
    if (is !== undefined && verdict !== undefined && added(is) === (verdict === 'reject')) return []
  }
  if (e.name === 'w:tc') {
    const own = child(e, 'w:tcPr'), change = own === undefined ? undefined : elementsOf(own).find((c) => c.name === 'w:cellIns' || c.name === 'w:cellDel'), verdict = change === undefined ? undefined : judge(change, change.name === 'w:cellIns' ? 'insert' : 'delete')
    if (change !== undefined && verdict !== undefined && (change.name === 'w:cellIns') === (verdict === 'reject')) return []
  }
  if (/Pr$|PrEx$|^w:tblGrid$/.test(e.name)) return [settledProperties(e, judge)]
  const blocks = e.name === 'w:body' || e.name === 'w:tc' || e.name === 'w:sdtContent' || e.name === 'w:footnote' || e.name === 'w:endnote' || e.name === 'w:hdr' || e.name === 'w:ftr' || e.name === 'w:txbxContent'
  const children = blocks ? settledBlocks(e.children, judge) : e.children.flatMap((c): readonly Node[] => (typeof c === 'string' ? [c] : settled(c, judge)))
  const same = children.length === e.children.length && children.every((c, i) => c === e.children[i])
  const next = same ? e : withChildren(e, e.name === 'w:tc' && !children.some((c) => typeof c !== 'string' && c.name === 'w:p') ? [...children, { name: 'w:p', attributes: {}, children: [] }] : children)
  return [withoutLoneRanges(e, next)]
}
function withoutLoneRanges(before: Element, after: Element): Element {
  if (before === after || !after.children.some((c) => typeof c !== 'string' && ranges.has(c.name))) return after
  return [...changesIn(after)].some((c) => c.name === 'w:moveFrom' || c.name === 'w:moveTo') ? after : drop(after, ...ranges)
}
function settledProperties(e: Element, judge: Judge): Element {
  let next = e
  for (const c of elementsOf(e)) {
    const kind = kindOfChange(c), verdict = kind === undefined ? undefined : judge(c, kind)
    if (kind === undefined) { const inside = c.children.length > 0 && c.name === 'w:rPr' ? settledProperties(c, judge) : c; if (inside !== c) next = withChildren(next, next.children.map((x) => (x === c ? inside : x))); continue }
    if (verdict === undefined) continue
    if (kind !== 'format' || verdict === 'accept' || c.name === 'w:numberingChange') { next = withChildren(next, next.children.filter((x) => x !== c)); continue }
    const old = elementsOf(c)[0], keeps = e.name === 'w:pPr' ? ['w:rPr', 'w:sectPr'] : e.name === 'w:sectPr' ? ['w:headerReference', 'w:footerReference'] : ['w:ins', 'w:del', 'w:moveFrom', 'w:moveTo']
    const kept = elementsOf(next).filter((x) => keeps.includes(x.name)), first = e.name === 'w:sectPr' || e.name === 'w:rPr'
    next = withChildren(next, first ? [...kept, ...(old?.children ?? [])] : [...(old?.children ?? []), ...kept])
  }
  return next
}

export const acceptAll: Judge = () => 'accept'
