import { isHiddenObject } from '@office/draw'
import { child, element, elementsOf, everyElement, withAttributes, withChildren, type AllowedNames, type Element, type Node } from '@office/ooxml'
import { codeForAll, placeForAll } from '../model/field-codes.ts'
import type { Formatting } from '../model/formatting.ts'
import { finishedRun } from '../model/run-format.ts'
import { fieldParts, type FieldParts } from '../model/shown-fields.ts'
import type { CleanFor, ShownBlock, ShownMemory, Uses } from '../model/shown-memory.ts'
import { firstElement, idAttribute, setting, valueOf, wholeOf } from '../model/tree.ts'
import { inTheText, isSeparator, isUnseenMath, withinCells, type Within } from '../model/what-is-drawn.ts'
import { relationForAll } from './names-in-copies.ts'

export interface Asked { readonly formatting: Formatting; readonly names: AllowedNames; readonly known: ReadonlySet<string>; readonly use: CleanFor; readonly pictures: (tree: Element) => Element; readonly memory: ShownMemory }
export interface ShownStory { readonly tree: Element | undefined; readonly uses: Uses }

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
  #marks = false
  get marks(): boolean { return this.#marks }
  constructor(roots: readonly Element[], asked: Asked) {
    this.#asked = asked
    this.#seen = look(roots, asked.formatting)
    this.#fields = fieldParts(roots, (run) => this.#seen.hidden.has(run))
  }
  many(children: readonly Node[], parent: Element | undefined): readonly Element[] {
    const shown: Element[] = [], inRun = parent !== undefined && isRun(parent)
    for (const c of children) {
      if (typeof c === 'string' || (!inRun && words.has(c.name))) continue
      for (const part of this.one(c)) shown.push(part)
    }
    return shown
  }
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
      case 'w:object': if (child(e, 'w:drawing') !== undefined) return this.many(elementsOf(e).filter((c) => c.name === 'w:drawing'), e); return [element('w:pict', {}, this.many(elementsOf(e).filter((c) => c.name !== 'o:OLEObject'), e))]
      case 'w:ffData': return [withChildren(e, elementsOf(e).flatMap((c) => (c.name === 'w:ddList' ? [chosenOnly(c)] : c.name === 'w:checkBox' ? [c] : [])))]
      case 'w:pStyle': case 'w:rStyle': case 'w:tblStyle': if (this.#asked.formatting.sheet.style(e.attributes['w:val']) === undefined) return []; break
      case 'w:bookmarkStart': this.#marks = true; return [withAttributes(e, { 'w:name': placeForAll(e.attributes['w:name'] ?? '') })]
      case 'w:bookmarkEnd': this.#marks = true; return [e]
      case 'a:graphicData': if (elementsOf(e).some(isHiddenObject)) return []; break
      case 'mc:AlternateContent': return this.#choice(e)
    }
    if (!this.#asked.names.has(e.name)) return []
    return this.#kept(e)
  }
  #uses(place: string | undefined, style?: string): void { if (place !== undefined) this.places.add(place); if (style !== undefined) { const its = this.#asked.formatting.sheet.named(style, 'paragraph') ?? this.#asked.formatting.sheet.named(style, 'character'); if (its !== undefined) this.styles.add(its.id) } }
  #style(id: string | undefined, within: Within = inTheText): void { if (id !== undefined && !within.gone) this.styles.add(id) }
  #choice(e: Element): readonly Element[] {
    const choice = child(e, 'mc:Choice'), fallback = child(e, 'mc:Fallback'), hasDrawing = (side: Element | undefined): boolean => side !== undefined && firstElement(side, 'w:drawing') !== undefined, isOld = choice === undefined || (hasDrawing(fallback) && !hasDrawing(choice)) || firstElement(e, 'w14:contentPart') !== undefined
    if (isOld) return this.many(fallback?.children ?? [], undefined)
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
const usesOf = ({ styles, lists, labels, places, marks }: Uses): Uses => ({ styles, lists, labels, places, marks })
export function allUses(uses: readonly Uses[]): Uses {
  const all = (of: (u: Uses) => ReadonlySet<string>): ReadonlySet<string> => { const out = new Set<string>(); for (const u of uses) for (const x of of(u)) out.add(x); return out }
  return { styles: all((u) => u.styles), lists: all((u) => u.lists), labels: all((u) => u.labels), places: all((u) => u.places), marks: uses.some((u) => u.marks) }
}
const standsAlone = (block: Element): boolean => { for (const e of everyElement(block)) { if (e.name === 'w:fldChar') return false; for (const name in e.attributes) if (name.startsWith('r:')) return false } return true }
function standingAlone(blocks: readonly Element[], asked: Asked): ReadonlySet<Element> {
  const alone = new Set<Element>(), { memory, use } = asked
  let open = 0
  for (const block of blocks) {
    if (open === 0 && (memory.has(use, block) || standsAlone(block))) { alone.add(block); continue }
    for (const e of everyElement(block)) if (e.name === 'w:fldChar') open = Math.max(0, open + (e.attributes['w:fldCharType'] === 'begin' ? 1 : e.attributes['w:fldCharType'] === 'end' ? -1 : 0))
  }
  return alone
}
function shownAlone(block: Element, asked: Asked): ShownBlock {
  const { looks } = asked.formatting
  return asked.memory.block(asked.use, block, looks, () => { const filter = new BlockFilter([block], asked); return { looks, nodes: filter.one(block).flatMap((e) => asked.names.clean(asked.pictures(e)) ?? []), uses: usesOf(filter) } })
}
export function shownStory(root: Element, asked: Asked): ShownStory {
  const container = root.name === 'w:document' ? child(root, 'w:body') : root, blocks = container === undefined ? [] : elementsOf(container), alone = standingAlone(blocks, asked), rest = new BlockFilter(blocks.filter((b) => !alone.has(b)), asked)
  if (container === undefined) return { tree: undefined, uses: usesOf(rest) }
  const bare = withChildren(container, []), [hull] = rest.one(container === root ? bare : withChildren(root, root.children.map((c) => (c === container ? bare : c)))), tree = hull === undefined ? undefined : asked.names.clean(asked.pictures(hull)), uses: Uses[] = []
  const nodes = blocks.flatMap((block) => { if (!alone.has(block)) return rest.one(block).flatMap((e) => asked.names.clean(asked.pictures(e)) ?? []); const its = shownAlone(block, asked); uses.push(its.uses); return its.nodes })
  return { tree: tree === undefined ? undefined : container === root ? withChildren(tree, nodes) : withChildren(tree, tree.children.map((c) => (typeof c !== 'string' && c.name === 'w:body' ? withChildren(c, nodes) : c))), uses: allUses([...uses, usesOf(rest)]) }
}
