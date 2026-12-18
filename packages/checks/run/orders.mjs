import { readFileSync, writeFileSync } from 'node:fs'
import { attribute, elementsOf, localName, readXml } from '../../ooxml/src/public.ts'

const folder = 'reference/ecma-376/part4/ECMA-376-4_5th_edition_december_2016/OfficeOpenXML-XMLSchema-Transitional/'
const files = { s: 'sml', c: 'dml-chart', a: 'dml-main', xdr: 'dml-spreadsheetDrawing', p: 'pml', w: 'wml', wp: 'dml-wordprocessingDrawing', pic: 'dml-picture' }
const roots = ['s:worksheet', 's:workbook', 's:styleSheet', 's:sst', 's:table', 's:comments', 's:externalLink', 's:calcChain', 's:metadata', 'xdr:wsDr', 'c:chartSpace', 'a:theme', 'p:presentation', 'p:sld', 'p:sldLayout', 'p:sldMaster', 'p:notes', 'p:notesMaster', 'p:cmLst', 'p:cmAuthorLst',
  'w:document', 'w:styles', 'w:numbering', 'w:hdr', 'w:ftr', 'w:footnotes', 'w:endnotes', 'w:comments', 'w:settings']
const spaces = {}, named = { complexType: new Map(), element: new Map(), group: new Map(), attributeGroup: new Map(), attribute: new Map() }, schemas = []
for (const [prefix, file] of Object.entries(files)) {
  const tree = readXml(readFileSync(`${folder}${file}.xsd`, 'utf8'))
  spaces[attribute(tree, 'targetNamespace')] = prefix
  schemas.push([prefix, tree])
}
spaces['http://schemas.openxmlformats.org/officeDocument/2006/relationships'] = 'r'
spaces['http://www.w3.org/XML/1998/namespace'] = 'xml'
for (const [prefix, tree] of schemas) {
  const scope = Object.fromEntries(Object.entries(tree.attributes).filter(([k]) => k.startsWith('xmlns')).map(([k, v]) => [k.slice(6), spaces[v]]))
  scope.xml = 'xml'
  for (const e of elementsOf(tree)) named[localName(e.name)]?.set(`${prefix}:${attribute(e, 'name')}`, { e, scope: { ...scope, own: prefix } })
}
const full = (name, scope) => { const at = name.indexOf(':'); return at < 0 ? `${scope['']}:${name}` : `${scope[name.slice(0, at)]}:${name.slice(at + 1)}` }
const out = new Map(), queue = []
const typeOf = (e, scope, owner) => {
  const inline = elementsOf(e).find((c) => localName(c.name) === 'complexType')
  if (inline) { const name = `${owner}.${attribute(e, 'name')}`; named.complexType.set(name, { e: inline, scope }); return name }
  const type = attribute(e, 'type')
  if (type === undefined || /^xsd?:/.test(type)) return undefined
  const name = full(type, scope)
  return named.complexType.has(name) ? name : undefined
}
function shape(typeName) {
  const { e, scope } = named.complexType.get(typeName), children = [], attributes = []
  let open = false
  const particle = (x, where, rank, optional, many) => {
    const kind = localName(x.name), most = attribute(x, 'maxOccurs') ?? '1', least = attribute(x, 'minOccurs') ?? '1'
    const more = many || most !== '1', can = optional || least === '0'
    if (kind === 'any') { open = true; return rank }
    if (kind === 'element') {
      const ref = attribute(x, 'ref'), target = ref === undefined ? undefined : named.element.get(full(ref, where))
      const name = ref === undefined ? `${where.own}:${attribute(x, 'name')}` : full(ref, where)
      const type = target ? typeOf(target.e, target.scope, `${name}`) : typeOf(x, where, typeName)
      children.push({ name, type, rank, optional: can, many: more, foreign: ref !== undefined && target === undefined })
      return rank + 1
    }
    if (kind === 'group') { const g = named.group.get(full(attribute(x, 'ref'), where)); return g ? elementsOf(g.e).filter((c) => localName(c.name) !== 'annotation').reduce((at, c) => particle(c, g.scope, at, can, more), rank) : (open = true, rank) }
    const inside = elementsOf(x).filter((c) => localName(c.name) !== 'annotation')
    if (kind === 'choice' || kind === 'all') return Math.max(rank, ...inside.map((c) => particle(c, where, rank, true, more || kind === 'choice' && false)), rank + 1)
    if (kind === 'sequence') {
      if (more) { for (const c of inside) particleFlat(c, where, rank, can); return rank + 1 }
      return inside.reduce((at, c) => particle(c, where, at, can, false), rank)
    }
    return rank
  }
  const particleFlat = (x, where, rank, optional) => { const before = children.length; particle(x, where, rank, optional, true); for (const c of children.slice(before)) { c.rank = rank; c.many = true; c.optional = true } }
  const body = (x, where) => {
    for (const c of elementsOf(x)) {
      const kind = localName(c.name)
      if (kind === 'attribute') { const ref = attribute(c, 'ref'); attributes.push((ref === undefined ? attribute(c, 'name') : full(ref, where)) + (attribute(c, 'use') === 'required' ? '!' : '')) }
      else if (kind === 'attributeGroup') { const g = named.attributeGroup.get(full(attribute(c, 'ref'), where)); if (g) body(g.e, g.scope) }
      else if (kind === 'complexContent' || kind === 'simpleContent') body(c, where)
      else if (kind === 'extension') { const base = named.complexType.get(full(attribute(c, 'base'), where)); if (base && !/^xsd?:/.test(attribute(c, 'base'))) body(base.e, base.scope); body(c, where) }
      else if (['sequence', 'choice', 'all', 'group'].includes(kind)) next = particle(c, where, next, false, false)
      else if (kind === 'anyAttribute') attributes.push('*')
    }
  }
  let next = 0
  body(e, scope)
  return { children, attributes, open }
}
const want = (name) => { if (name !== undefined && !out.has(name)) { out.set(name, undefined); queue.push(name) } }
const starts = roots.map((r) => { const found = named.element.get(r), type = typeOf(found.e, found.scope, r); want(type); return [r, type] })
while (queue.length) { const name = queue.shift(), made = shape(name); out.set(name, made); for (const c of made.children) want(c.type) }
const short = (name, own) => name.startsWith(`${own}:`) ? name.slice(own.length + 1) : name
const text = ({ children, attributes, open }, own) => `${open ? '~' : ''}${children.map((c) => `${c.rank}${c.optional ? (c.many ? '*' : '?') : c.many ? '+' : '!'}${short(c.name, own)}${c.type ? `=${short(c.type, own)}` : ''}`).join(' ')}|${[...new Set(attributes)].join(' ')}`
const lines = [...out].sort(([a], [b]) => (a < b ? -1 : 1)).map(([name, made]) => `  ['${name}', '${text(made, name.slice(0, name.indexOf(':')))}'],`)
writeFileSync('packages/ooxml/src/check/shapes.data.ts', `export const namespaces: ReadonlyMap<string, string> = new Map([\n${Object.entries(spaces).map(([uri, prefix]) => `  ['${uri}', '${prefix}'],`).join('\n')}\n])\nexport const roots: ReadonlyMap<string, string> = new Map([\n${starts.map(([r, t]) => `  ['${r}', '${t}'],`).join('\n')}\n])\nexport const shapes: ReadonlyMap<string, string> = new Map([\n${lines.join('\n')}\n])\n`)
console.log(`${out.size} types`)
