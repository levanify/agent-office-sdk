import { bytesOfText, canonicalXml, OfficePackage, relationsPath, textOfBytes } from '@office/ooxml'

const relations = ['http://purl.oclc.org/ooxml/officeDocument/relationships', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'] as const
const isXml = (path: string): boolean => /\.(xml|rels)$/i.test(path)
export function upgraded(given: OfficePackage): OfficePackage {
  const [strict, usual] = relations, parts = sameCapitals(given)
  if (parts.text('_rels/.rels')?.includes(strict) !== true) return parts
  return new OfficePackage(new Map(parts.paths.flatMap((path): readonly (readonly [string, Uint8Array])[] => {
    const bytes = parts.bytes(path)
    return bytes === undefined ? [] : [[path, isXml(path) ? bytesOfText(canonicalXml(textOfBytes(bytes)).replaceAll(strict, usual)) : bytes]]
  })))
}

function sameCapitals(parts: OfficePackage): OfficePackage {
  const real = new Map(parts.paths.map((p): readonly [string, string] => [p.toLowerCase(), p])), right = new Map(parts.paths.map((p): readonly [string, string] => [relationsPath(p).toLowerCase(), relationsPath(p)]))
  const named = (path: string): string => (path.endsWith('.rels') ? right.get(path.toLowerCase()) ?? path : path), wrong = (r: { readonly target: string; readonly external: boolean }): boolean => !r.external && !parts.has(r.target) && real.has(r.target.toLowerCase())
  const owners = ['', ...parts.paths.filter((p) => !p.endsWith('.rels'))]
  if (parts.paths.every((p) => named(p) === p) && !owners.some((p) => parts.has(relationsPath(p)) && parts.relations(p).some(wrong))) return parts
  const next = new OfficePackage(new Map(parts.paths.map((p): readonly [string, Uint8Array] => [named(p), parts.bytes(p) ?? new Uint8Array()])))
  for (const p of owners) if (next.relations(p).some(wrong)) next.setRelations(p, next.relations(p).map((r) => (wrong(r) ? { ...r, target: real.get(r.target.toLowerCase()) ?? r.target } : r)))
  return next
}
