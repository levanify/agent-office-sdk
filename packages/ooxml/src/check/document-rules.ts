import type { OfficePackage } from '../package/office-package.ts'
import { attribute, childrenOf, everyElement, type Element } from '../xml/element.ts'
import { found, type Fault, type Found } from './fault.ts'
import { relationName } from './package-relations.ts'

const changes: ReadonlySet<string> = new Set(['w:ins', 'w:del', 'w:moveFrom', 'w:moveTo'])
export function checkDocument(pkg: OfficePackage, path: string, read: (path: string) => { readonly tree: Element } | undefined): readonly Fault[] {
  const document = read(path)?.tree, faults: Fault[] = [], add = (f: Found): void => { faults.push({ ...f, part: path }) }
  if (document === undefined) return faults
  const part = (kind: string): Element | undefined => { const target = pkg.relations(path).find((r) => relationName(r) === kind && !r.external)?.target; return target === undefined ? undefined : read(target)?.tree }
  const styles = new Set(childrenOf(part('styles'), 'w:style').map((s) => attribute(s, 'w:styleId'))), lists = new Set(childrenOf(part('numbering'), 'w:num').map((n) => attribute(n, 'w:numId'))), comments = new Set(childrenOf(part('comments'), 'w:comment').map((c) => attribute(c, 'w:id')))
  const notes = new Map([['w:footnoteReference', new Set(childrenOf(part('footnotes'), 'w:footnote').map((n) => attribute(n, 'w:id')))], ['w:endnoteReference', new Set(childrenOf(part('endnotes'), 'w:endnote').map((n) => attribute(n, 'w:id')))]])
  const bookmarks = new Set<string>(), open = new Set<string>(), changed = new Set<string>()
  for (const e of everyElement(document)) {
    const value = attribute(e, 'w:val') ?? '', id = attribute(e, 'w:id') ?? ''
    if ((e.name === 'w:pStyle' || e.name === 'w:rStyle' || e.name === 'w:tblStyle') && styles.size > 0 && !styles.has(value)) add(found('number out of range', e.name, 'This style is not there'))
    if (e.name === 'w:numId' && value !== '0' && !lists.has(value)) add(found('number out of range', 'w:numId', 'This list is not there'))
    if (e.name === 'w:commentReference' && !comments.has(id)) add(found('number out of range', e.name, 'This comment is not there'))
    if (notes.get(e.name)?.has(id) === false) add(found('number out of range', e.name, 'This note is not there'))
    if (e.name === 'w:bookmarkStart') { if (bookmarks.has(id)) add(found('same id', 'w:bookmarkStart', 'Two bookmarks have the same ID')); bookmarks.add(id); open.add(id) }
    if (e.name === 'w:bookmarkEnd') open.delete(id)
    if (changes.has(e.name)) { if (changed.has(`${e.name} ${id}`)) add(found('same id', e.name, 'Two changes have the same ID')); changed.add(`${e.name} ${id}`) }
    if (e.name === 'w:tc' && !e.children.some((c) => typeof c !== 'string' && (c.name === 'w:p' || c.name === 'w:sdt' || c.name === 'w:altChunk'))) add(found('missing element', 'w:tc', 'A cell of a table needs a paragraph'))
  }
  if (open.size > 0) add(found('missing element', 'w:bookmarkEnd', 'A bookmark does not end'))
  return faults
}
