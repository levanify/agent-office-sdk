import { bytesOfText, child, element, elementsOf, mapElements, OfficePackage, textOf, withAttributes, withChildren, type Element, type Node, type Relation } from '@office/ooxml'
import { valueOf } from '../model/tree.ts'

export interface Habits { readonly names?: boolean; readonly ownParts?: boolean; readonly controls?: boolean; readonly defaults?: boolean }
const main = 'word/document.xml', storyPart = /^word\/(document|(header|footer)\w*|footnotes|endnotes|comments)\.xml$/, namesStyle = /^w:(pStyle|rStyle|tblStyle|basedOn|next|link)$/
const renamed = (id: string): string => `Formatvorlage${Array.from(id).reduce((n, c) => (n * 31 + c.charCodeAt(0)) % 1_000_000_007, 7)}`
const flat = (e: Element, change: (c: Element) => readonly Node[]): Element => withChildren(e, e.children.flatMap((c) => (typeof c === 'string' ? [c] : change(flat(c, change)))))

function splitRun(run: Element): readonly Element[] {
  const texts = elementsOf(run).filter((c) => c.name !== 'w:rPr'), [only] = texts, properties = child(run, 'w:rPr')
  if (texts.length !== 1 || only?.name !== 'w:t') return [withAttributes(run, { 'w:rsidR': '00AA11BB' })]
  const text = Array.from(textOf(only)), at = Math.floor(text.length / 2)
  if (text.length < 4) return [run]
  const part = (said: string, rsid: string): Element => element('w:r', { 'w:rsidRPr': rsid }, [...(properties === undefined ? [] : [properties]), element('w:t', { 'xml:space': 'preserve' }, [said])])
  return [part(text.slice(0, at).join(''), '00AA11BB'), element('w:proofErr', { 'w:type': 'spellStart' }), part(text.slice(at).join(''), '00CC22DD')]
}
function withDefaults(e: Element): Element {
  if (e.name === 'w:rPr') return withChildren(e, [...e.children, ...(child(e, 'w:lang') === undefined ? [element('w:lang', { 'w:val': 'de-DE' })] : [])])
  if (e.name === 'w:tcPr' && child(e, 'w:vAlign') === undefined) return withChildren(e, [...e.children, element('w:vAlign', { 'w:val': 'top' })])
  return e
}
function numbered(root: Element): Element {
  const counts = new Map<string, number>()
  return mapElements(root, (e) => {
    if (e.name !== 'wp:docPr' && e.name !== 'pic:cNvPr') return e
    const n = (counts.get(e.name) ?? 100) + 7
    counts.set(e.name, n)
    return withAttributes(e, { id: String(n) })
  })
}
const shifted = (value: string | undefined, by: number): string | undefined => (value === undefined || !/^\d+$/.test(value) || value === '0' ? value : String(Number(value) + by))

export function savedByWord(bytes: Uint8Array, { names = true, ownParts = true, controls = true, defaults = true }: Habits = {}): Uint8Array {
  const from = OfficePackage.open(bytes), to = from.copy(), moves = new Map<string, string>(), relations = new Map<string, ReadonlyMap<string, string>>()
  if (names) for (const path of from.paths) if (/^word\/(header|footer)\w*\.xml$|^word\/media\//.test(path)) moves.set(path, path.startsWith('word/media/') ? path.replace(/\/[^/]*(\.\w+)$/, `/image${moves.size + 41}$1`) : path.replace(/(?<=\/)(header|footer)\w*\.xml$/, `$1${moves.size + 31}.xml`))
  const dropped = (r: Relation): boolean => !ownParts && r.type.endsWith('/customXml')
  for (const path of from.paths) {
    if (path.endsWith('.rels') || path.startsWith('[')) continue
    const own = from.relations(path)
    if (own.length === 0) continue
    const ids = new Map(own.map((r, i) => [r.id, names ? `rId${own.length - i + 50}` : r.id] as const))
    relations.set(path, ids)
    to.setRelations(path, [...own].reverse().filter((r) => !dropped(r)).map((r) => ({ ...r, id: ids.get(r.id) ?? r.id, target: moves.get(r.target) ?? r.target })))
  }
  if (!ownParts) for (const path of from.paths) if (path.startsWith('customXml/')) to.remove(path)
  for (const path of from.paths.filter((p) => storyPart.test(p) || /^word\/(styles|numbering)\.xml$/.test(p))) {
    const tree = from.xml(path)
    if (tree === undefined) continue
    const story = storyPart.test(path), ids = relations.get(path)
    const next = flat(numbered(mapElements(tree, (e) => {
      const attributes = Object.fromEntries(Object.entries(e.attributes).map(([name, value]) => [name, name.startsWith('r:') ? ids?.get(value) ?? value : value])), same = { ...e, attributes }
      if (names && namesStyle.test(e.name)) return withAttributes(same, { 'w:val': renamed(valueOf({ ...e, children: [e] }, e.name) ?? '') })
      if (names && e.name === 'w:style') return withAttributes(same, { 'w:styleId': renamed(e.attributes['w:styleId'] ?? '') })
      if (names && e.name === 'w:numId') return withAttributes(same, { 'w:val': shifted(e.attributes['w:val'], 5) })
      if (names && e.name === 'w:num') return withAttributes(same, { 'w:numId': shifted(e.attributes['w:numId'], 5) })
      if (/^w:(bookmark|comment(Range)?)(Start|End|Reference)$/.test(e.name) && e.name.startsWith('w:bookmark')) return withAttributes(same, { 'w:id': shifted(e.attributes['w:id'], 400) })
      return defaults && story ? withDefaults(same) : same
    })), (e) => {
      if (!controls && e.name === 'w:sdt' && (valueOf(child(e, 'w:sdtPr'), 'w:tag') ?? '').startsWith('office:')) return child(e, 'w:sdtContent')?.children ?? []
      if (!story) return [e]
      if (e.name === 'w:p') return [withAttributes(e, { 'w:rsidR': '00AA11BB', 'w:rsidRDefault': '00CC22DD' })]
      return e.name === 'w:r' ? splitRun(e) : [e]
    })
    const at = moves.get(path) ?? path, type = from.contentType(path)
    if (at !== path) { to.remove(path); to.setRelations(at, from.relations(path).map((r) => ({ ...r, id: ids?.get(r.id) ?? r.id, target: moves.get(r.target) ?? r.target }))) }
    to.setXml(at, next, type)
  }
  for (const [path, at] of moves) if (!storyPart.test(path)) { const held = from.bytes(path), type = from.contentType(path); to.remove(path); if (held !== undefined) to.setBytes(at, held, type) }
  return to.save(1)
}
export const editedXml = (bytes: Uint8Array, change: (xml: string) => string, path = main): Uint8Array => {
  const parts = OfficePackage.open(bytes), before = parts.text(path) ?? '', after = change(before)
  if (after === before) throw new Error(`Nothing was changed in ${path}`)
  parts.setBytes(path, bytesOfText(after))
  return parts.save(1)
}
