import { isHiddenObject } from '@office/draw'
import { child, element, elementsOf, everyElement, withAttributes, withChildren, type AllowedNames, type Element, type Node } from '@office/ooxml'
import { codeForAll, placeForAll } from '../model/field-codes.ts'
import type { Formatting } from '../model/formatting.ts'
import { finishedRun } from '../model/run-format.ts'
import { fieldParts, type FieldParts } from '../model/shown-fields.ts'
import { idAttribute, setting, valueOf, wholeOf } from '../model/tree.ts'
import { inTheText, isSeparator, isUnseenMath, withinCells, type Within } from '../model/what-is-drawn.ts'
import { relationForAll } from './names-in-copies.ts'

export type CleanFor = 'file' | 'screen'
export interface Asked { readonly formatting: Formatting; readonly names: AllowedNames; readonly known: ReadonlySet<string>; readonly use: CleanFor; readonly pictures: (tree: Element) => Element }
export interface Uses { readonly styles: ReadonlySet<string>; readonly lists: ReadonlySet<string>; readonly labels: ReadonlySet<string>; readonly places: ReadonlySet<string>; readonly marks: boolean }
export interface ShownBlocks { readonly nodes: readonly Element[]; readonly uses: Uses }

const around: ReadonlySet<string> = new Set(['w:hyperlink', 'w:fldSimple', 'w:sdt', 'm:oMath', 'm:oMathPara']), outOfWay: ReadonlySet<string> = new Set(['w:smartTag', 'w:customXml'])
const words: ReadonlySet<string> = new Set(['w:t', 'w:instrText', 'm:t']), separating: ReadonlySet<string> = new Set(['w:rPr', 'w:separator', 'w:continuationSeparator'])
const isRun = (e: Element): boolean => e.name === 'w:r' || e.name === 'm:r'
const holdsRuns = (nodes: readonly Node[]): boolean => nodes.some((c) => typeof c !== 'string' && [...everyElement(c)].some(isRun))
const onlyLook = (nodes: readonly Node[]): boolean => nodes.every((c) => typeof c !== 'string' && c.name === 'w:rPr')
const same = (e: Element, children: readonly Node[]): Element => (children.length === e.children.length && children.every((c, i) => c === e.children[i]) ? e : withChildren(e, children))
export const isOwnControl = (sdt: Element): boolean => valueOf(child(sdt, 'w:sdtPr'), 'w:tag')?.startsWith('office:') === true

function chosenOnly(list: Element): Element {
  const chosen = wholeOf(valueOf(list, 'w:result')) ?? wholeOf(valueOf(list, 'w:default')) ?? 0, entries = elementsOf(list).filter((c) => c.name === 'w:listEntry')
  return withChildren(list, list.children.map((c) => (typeof c === 'string' || c.name !== 'w:listEntry' || c === entries[chosen] ? c : withAttributes(c, { 'w:val': '' }))))
}
interface Seen { readonly within: ReadonlyMap<Element, Within>; readonly hidden: ReadonlySet<Element> }
function look(roots: readonly Element[], formatting: Formatting): Seen {
  const within = new Map<Element, Within>(), hidden = new Set<Element>()
  const walk = (e: Element, here: Within, p: Element | undefined, cells: ReadonlyMap<Element, Within>): void => {
    if (e.name === 'w:p') within.set(e, here)
    if (isRun(e) && (p === undefined || here.gone || formatting.run(e, p, here.layers).hidden)) hidden.add(e)
    const inside = e.name === 'w:tbl' ? withinCells(e, formatting, here) : cells
    if (e.name === 'w:tbl') within.set(e, here)
    for (const c of elementsOf(e)) walk(c, inside.get(c) ?? here, e.name === 'w:p' ? e : e.name === 'w:txbxContent' ? undefined : p, inside)
  }
  for (const root of roots) walk(root, inTheText, undefined, new Map())
  return { within, hidden }
}

class BlockFilter {
  readonly #asked: Asked
  readonly #seen: Seen
  readonly #fields: FieldParts
  readonly styles = new Set<string>()
  readonly lists = new Set<string>()
  readonly labels = new Set<string>()
  readonly places = new Set<string>()
  marks = false
  constructor(roots: readonly Element[], asked: Asked) {
    this.#asked = asked
    this.#seen = look(roots, asked.formatting)
    this.#fields = fieldParts(roots, (run) => this.#seen.hidden.has(run))
  }
  many(children: readonly Node[], parent: Element | undefined): readonly Element[] { return children.flatMap((c) => (typeof c === 'string' || (words.has(c.name) && (parent === undefined || !isRun(parent))) ? [] : this.one(c))) }
  #losesWords(e: Element): boolean { return [...everyElement(e)].some((r) => this.#seen.hidden.has(r) || this.#fields.unseen.has(r)) }
  #bare(e: Element): readonly Element[] { return this.many(e.name === 'w:sdt' ? child(e, 'w:sdtContent')?.children ?? [] : e.children, e) }
  one(e: Element): readonly Element[] {
    if (this.#fields.unseen.has(e) || isUnseenMath(e) || isHiddenObject(e)) return []
    if (outOfWay.has(e.name)) return this.#bare(e)
    switch (e.name) {
      case 'w:p': return [this.#paragraph(e)]
      case 'w:r': case 'm:r': return this.#run(e)
      case 'w:tbl': this.#style(valueOf(child(e, 'w:tblPr'), 'w:tblStyle'), this.#seen.within.get(e)); break
      case 'w:rPr': this.#style(valueOf(e, 'w:rStyle')); break
      case 'w:footnote': case 'w:endnote': if (isSeparator(e)) return [this.#separator(e)]; break
      case 'w:instrText': { const its = this.#fields.codes.get(e); if (its === undefined) return []; this.#uses(its.place, its.style); return [withChildren(e, [its.code])] }
      case 'w:sdt': if (isOwnControl(e) && (this.#asked.use === 'file' || this.#losesWords(e))) return this.#bare(e); break
      case 'w:object': return [element('w:pict', {}, this.many(elementsOf(e).filter((c) => c.name !== 'o:OLEObject'), e))]
      case 'w:ffData': return [withChildren(e, elementsOf(e).flatMap((c) => (c.name === 'w:ddList' ? [chosenOnly(c)] : c.name === 'w:checkBox' ? [c] : [])))]
      case 'w:pStyle': case 'w:rStyle': case 'w:tblStyle': if (this.#asked.formatting.sheet.style(e.attributes['w:val']) === undefined) return []; break
      case 'w:bookmarkStart': this.marks = true; return [withAttributes(e, { 'w:name': placeForAll(e.attributes['w:name'] ?? '') })]
      case 'w:bookmarkEnd': this.marks = true; return [e]
      
      case 'mc:AlternateContent': return this.#choice(e)
    }
    if (!this.#asked.names.has(e.name)) return []
    return this.#kept(e)
  }
  #uses(place: string | undefined, style?: string): void { if (place !== undefined) this.places.add(place); if (style !== undefined) { const its = this.#asked.formatting.sheet.named(style, 'paragraph') ?? this.#asked.formatting.sheet.named(style, 'character'); if (its !== undefined) this.styles.add(its.id) } }
  #style(id: string | undefined, within: Within = inTheText): void { if (id !== undefined && !within.gone) this.styles.add(id) }
  #choice(e: Element): readonly Element[] {
    const choice = child(e, 'mc:Choice'), fallback = child(e, 'mc:Fallback'), isNew = choice === undefined || [...everyElement(e)].some((x) => x.name === 'w14:contentPart' || x.name === 'wpc:wpc')
    if (isNew) return this.many(fallback?.children ?? [], undefined)
    const inside = this.many(choice.children, undefined)
    return inside.length === 0 ? [] : [withChildren(e, [withChildren(choice, inside)])]
  }
  #kept(e: Element): readonly Element[] {
    const { known } = this.#asked, changes: Record<string, string | undefined> = {}
    if (e.name === 'w:fldSimple') { const its = codeForAll(e.attributes['w:instr'] ?? ''); if (its === undefined) return this.#bare(e); this.#uses(its.place, its.style); changes['w:instr'] = its.code }
    if (e.name === 'w:hyperlink') {
      const to = e.attributes['r:id'], anchor = e.attributes['w:anchor']
      if (to === undefined ? anchor === undefined || anchor === '' : !known.has(to)) return this.#bare(e)
      if (anchor !== undefined) { const place = placeForAll(anchor); this.#uses(place); changes['w:anchor'] = place }
    }
    const pictures = e.name === 'a:blip' || e.name === 'v:imagedata' || e.name === 'v:fill' || e.name === 'v:stroke'
    for (const [name, value] of Object.entries(e.attributes)) if (name.startsWith('r:') && !pictures && value !== '') { if (!known.has(value)) return []; changes[name] = relationForAll(value) }
    const next = this.many(e.children, e), said = e.children.filter((c) => typeof c === 'string')
    if (around.has(e.name) && !holdsRuns(next) && holdsRuns(e.children)) return e.name.startsWith('m:') ? [] : this.#bare(e)
    if (Object.keys(changes).every((name) => changes[name] === e.attributes[name])) return [same(e, [...said, ...next])]
    return [withChildren(withAttributes(e, changes), [...said, ...next])]
  }
  #run(e: Element): readonly Element[] {
    const isHidden = this.#seen.hidden.has(e), next = this.many(isHidden ? elementsOf(e).filter((c) => c.name === 'w:rPr' || c.name === 'w:fldChar' || c.name === 'w:instrText') : e.children, e)
    return onlyLook(next) && (isHidden || e.children.length > next.length) ? [] : [same(e, next)]
  }
  #separator(note: Element): Element { return withChildren(note, elementsOf(note).filter((p) => p.name === 'w:p').map((p) => withChildren(p, elementsOf(p).flatMap((r) => (r.name === 'w:pPr' ? this.one(r) : r.name === 'w:r' && child(r, 'w:vanish') === undefined ? [withChildren(r, elementsOf(r).filter((c) => separating.has(c.name)))] : []))))) }
  #paragraph(p: Element): Element {
    const { formatting } = this.#asked, within = this.#seen.within.get(p) ?? inTheText, { list } = formatting.paragraph(p, within.layers), mark = formatting.mark(p, within.layers), level = list === undefined ? undefined : formatting.numbering.level(list.list, list.level)
    const label = level !== undefined && !within.gone && !finishedRun({ ...formatting.markLayers(p, within.layers), ...level.run }).hidden, inside = this.many(p.children.filter((c) => typeof c === 'string' || c.name !== 'w:pPr'), p), own = child(p, 'w:pPr')
    if (list !== undefined) this.lists.add(list.list)
    if (list !== undefined && label) this.labels.add(`${list.list}/${list.level}`)
    const isBare = within.gone || (mark.hidden && !label && inside.every((c) => c.name.startsWith('w:bookmark')))
    if (!isBare) { this.#style(formatting.styleOf(p)); return same(p, [...(own === undefined ? [] : this.one(own)), ...inside]) }
    const section = child(own, 'w:sectPr'), place = list === undefined ? [] : [element('w:numPr', {}, [setting('w:ilvl', list.level), setting('w:numId', list.list)])], properties = [...place, ...(mark.hidden ? [element('w:rPr', {}, [element('w:vanish')])] : []), ...(section === undefined ? [] : this.one(section))]
    const kept = Object.fromEntries(Object.entries(p.attributes).filter(([name]) => name === idAttribute || name === 'w14:paraId' || name.startsWith('xmlns:')))
    return { name: p.name, attributes: kept, children: [...(properties.length === 0 ? [] : [element('w:pPr', {}, properties)]), ...inside] }
  }
}
export function shownBlocks(roots: readonly Element[], asked: Asked): ShownBlocks {
  const filter = new BlockFilter(roots, asked), nodes = filter.many(roots, undefined).flatMap((e) => asked.names.clean(asked.pictures(e)) ?? []), { styles, lists, labels, places, marks } = filter
  return { nodes, uses: { styles, lists, labels, places, marks } }
}
