import { bytesOfText, element, elementsOf, everyElement, readXml, textOfBytes, withChildren, writeXml, type Element } from '@office/ooxml'
import { cleanTree, opensOutside, settingStays, typeStays, type CleanFor } from '../model/clean-tree.ts'
import type { DocReader } from '../model/doc.ts'
import { contentTypes, relationTypes, type Part } from '../model/parts.ts'
import { acceptAll, settled } from '../model/tracked.ts'
import { idOf, isOn } from '../model/tree.ts'
import { reached } from './pruned-parts.ts'
import { withoutComments } from './write-comments.ts'

export function cleanParts(doc: DocReader, trees: ReadonlyMap<string, Element>, use: CleanFor = 'file'): ReadonlyMap<string, Part> {
  const stays = (path: string): boolean => typeStays(doc.part(path)?.type), out = new Map<string, Part>()
  for (const path of doc.paths) {
    const part = doc.part(path)
    if (part === undefined || path === '' || !stays(path)) continue
    const relations = part.relations.filter((r) => (r.external ? opensOutside(r) : stays(r.target))), known = new Set(relations.map((r) => r.id)), type = path === doc.main ? contentTypes.document : part.type
    const tree = trees.get(path) ?? (part.type.endsWith('xml') && part.content.kind === 'bytes' ? readXml(textOfBytes(part.content.bytes)) : undefined)
    if (tree === undefined) { out.set(path, { ...part, type, relations }); continue }
    const [accepted = tree] = trees.has(path) ? settled(use === 'file' ? withoutComments(tree, 'all') : tree, acceptAll) : [tree], cleaned = cleanTree(doc, accepted, known, use)
    out.set(path, { type, relations, content: trees.has(path) ? { kind: 'tree', tree: path === doc.related('settings') ? withChildren(cleaned, elementsOf(cleaned).filter((e) => settingStays(e.name))) : cleaned } : { kind: 'bytes', bytes: bytesOfText(writeXml(cleaned)) } })
  }
  out.set('', { type: '', relations: [{ id: 'rId1', type: relationTypes.document, target: doc.main, external: false }, { id: 'rId2', type: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', target: 'docProps/core.xml', external: false }], content: { kind: 'bytes', bytes: new Uint8Array() } })
  out.set('docProps/core.xml', { type: contentTypes.core, relations: [], content: { kind: 'bytes', bytes: bytesOfText(writeXml(coreProperties(doc.title))) } })
  const seen = reached(out)
  return new Map([...out].filter(([path]) => seen.has(path)))
}
export const coreProperties = (title: string): Element => element('cp:coreProperties', { 'xmlns:cp': 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties', 'xmlns:dc': 'http://purl.org/dc/elements/1.1/', 'xmlns:dcterms': 'http://purl.org/dc/terms/', 'xmlns:xsi': 'http://www.w3.org/2001/XMLSchema-instance' }, [element('dc:title', {}, [title])])

export const hasHiddenText = (doc: DocReader): boolean => doc.stories.some((s) => s.blocks.some((b) => idOf(b) !== undefined && [...everyElement(b)].some((e) => e.name === 'w:vanish' && isOn(e.attributes['w:val']))))
