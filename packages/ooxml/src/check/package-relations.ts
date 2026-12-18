import type { OfficePackage, Relation } from '../package/office-package.ts'
import { elementsOf } from '../xml/element.ts'
import { expectedTypes } from './expected-types.data.ts'
import { found, type Fault, type Found } from './fault.ts'

export const relationName = (r: Relation): string => r.type.slice(r.type.lastIndexOf('/') + 1)
const ownerOf = (path: string): string => { const m = /^(.*?)_rels\/(.*)\.rels$/.exec(path); return m === null ? '' : `${m[1] ?? ''}${m[2] ?? ''}` }
export function checkRelations(pkg: OfficePackage): readonly Fault[] {
  const faults: Fault[] = [], reached = new Set<string>(), everyPath = new Map(pkg.paths.map((p) => [p.toLowerCase(), p]))
  const add = (part: string, f: Found): void => { faults.push({ ...f, part }) }
  if (everyPath.size !== pkg.paths.length) add('', found('same name', 'package', 'Two parts differ only in capital letters'))
  for (const path of pkg.paths) {
    if (/\\|\/\/|^\/|\/$|\.\//.test(path)) add(path, found('bad path', path, 'A part cannot have this path'))
    if (path !== '[Content_Types].xml' && pkg.contentType(path) === undefined) add(path, found('no content type', path, 'The list of content types does not name this part'))
    if (!path.endsWith('.rels')) continue
    const owner = ownerOf(path), ids = new Set<string>()
    if (owner !== '' && !pkg.has(owner)) add(path, found('missing part', owner, 'These relations belong to a part that is not there'))
    for (const r of pkg.relations(owner)) {
      if (r.id === '' || r.type === '') add(owner, found('relation without id', r.id, 'A relation needs an ID and a type'))
      if (ids.has(r.id)) add(owner, found('same relation id', r.id, 'Two relations have the same ID'))
      ids.add(r.id)
      if (r.external) continue
      const target = r.target.split('#')[0] ?? ''
      if (!everyPath.has(target.toLowerCase()) && target !== '' && !target.endsWith('/') && !/^NULL$/i.test(target)) { add(owner, found('relation without target', `${r.id} ${relationName(r)}`, `${r.target} is not in the package`)); continue }
      reached.add(everyPath.get(target.toLowerCase()) ?? target)
      const wanted = expectedTypes.get(relationName(r)), type = pkg.contentType(target)
      if (wanted !== undefined && type !== undefined && !wanted.some((w) => type.startsWith(w))) add(target, found('wrong content type', relationName(r), `${type} is not the type of such a part`))
    }
  }
  for (const path of pkg.paths) if (path !== '[Content_Types].xml' && !path.endsWith('.rels') && !reached.has(path)) add(path, found('unused part', path, 'No relation leads to this part'))
  const types = pkg.xml('[Content_Types].xml'), named = new Set<string>()
  for (const t of types === undefined ? [] : elementsOf(types)) {
    const name = (t.attributes['PartName'] ?? t.attributes['Extension'] ?? '').toLowerCase()
    if (named.has(name)) add('[Content_Types].xml', found('same name', name, 'Named twice'))
    named.add(name)
    if (t.name === 'Override' && !everyPath.has(name.slice(1))) add('[Content_Types].xml', found('content type without part', name, 'This part is not in the package'))
  }
  return faults
}
export const usedRelations = (text: string): ReadonlySet<string> => new Set([...text.matchAll(/\sr:(?:id|embed|link|pict|dm|lo|qs|cs|topLeft|topRight|bottomLeft|bottomRight|blip|href)="([^"]*)"/g)].map((m) => m[1] ?? ''))
export function checkUsed(pkg: OfficePackage, part: string, text: string): readonly Found[] {
  const ids = new Set(pkg.relations(part).map((r) => r.id))
  return [...usedRelations(text)].filter((id) => id !== '' && !ids.has(id)).map((id) => found('relation without target', id, 'The part uses a relation that it does not have'))
}
