import { ShownPictures, type PictureCutter } from '@office/draw'
import { bytesOfText, canonicalXml, element, elementsOf, everyElement, readXml, textOfBytes, withChildren, writeXml, type Element, type Relation } from '@office/ooxml'
import { cleanTree, opensOutside, settingStays, typeStays, type CleanFor } from '../model/clean-tree.ts'
import type { DocReader } from '../model/doc.ts'
import { contentTypes, relationTypes, type Part } from '../model/parts.ts'
import { acceptAll, settled } from '../model/tracked.ts'
import { idOf, isOn } from '../model/tree.ts'
import { withoutLooseNotes } from './loose-notes.ts'
import { pruned, reached } from './pruned-parts.ts'
import { withoutComments } from './write-comments.ts'

export function cleanParts(doc: DocReader, trees: ReadonlyMap<string, Element>, use: CleanFor = 'file', cut?: PictureCutter, title = doc.title): ReadonlyMap<string, Part> {
  const pictures = new ShownPictures('word/media', cut)
  const stays = (path: string): boolean => typeStays(doc.part(path)?.type), out = new Map<string, Part>()
  for (const path of doc.paths) {
    const part = doc.part(path)
    if (part === undefined || path === '' || !stays(path) || isPicture(part.type)) continue
    const relations = part.relations.filter((r) => (r.external ? opensOutside(r) : stays(r.target))), known = new Set(relations.map((r) => r.id)), type = path === doc.main ? contentTypes.document : part.type
    const tree = trees.get(path) ?? (part.type.endsWith('xml') && part.content.kind === 'bytes' ? readXml(canonicalXml(textOfBytes(part.content.bytes))) : undefined)
    if (tree === undefined) { out.set(path, { ...part, type, relations }); continue }
    const links: Relation[] = relations.filter((r) => r.external || !isPicture(doc.part(r.target)?.type ?? '')), given = new Map<string, string>()
    const read = (id: string): Uint8Array | undefined => { const r = relations.find((x) => x.id === id && !x.external), its = r === undefined ? undefined : doc.part(r.target)?.content; return its?.kind === 'bytes' ? its.bytes : undefined }
    const refer = (target: string): string => { const id = given.get(target) ?? `rIdPicture${given.size + 1}`; if (!given.has(target)) links.push({ id, type: relationTypes.image, target, external: false }); given.set(target, id); return id }
    const [accepted = tree] = trees.has(path) ? settled(use === 'file' ? withoutComments(tree, 'all') : tree, acceptAll) : [tree], cleaned = pictures.shown(cleanTree(doc, accepted, known, use), read, refer)
    out.set(path, { type, relations: links, content: trees.has(path) ? { kind: 'tree', tree: path === doc.related('settings') ? withChildren(cleaned, elementsOf(cleaned).filter((e) => settingStays(e.name))) : cleaned } : { kind: 'bytes', bytes: bytesOfText(writeXml(cleaned)) } })
  }
  for (const [path, { bytes, type }] of pictures.made) out.set(path, { type, relations: [], content: { kind: 'bytes', bytes } })
  out.set('', { type: '', relations: [{ id: 'rId1', type: relationTypes.document, target: doc.main, external: false }, { id: 'rId2', type: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', target: 'docProps/core.xml', external: false }], content: { kind: 'bytes', bytes: new Uint8Array() } })
  out.set('docProps/core.xml', { type: contentTypes.core, relations: [], content: { kind: 'bytes', bytes: bytesOfText(writeXml(coreProperties(title))) } })
  const cleaned = new Map([...out].flatMap(([path, part]) => (part.content.kind === 'tree' ? [[path, part.content.tree] as const] : [])))
  for (const [path, tree] of withoutLooseNotes(doc, cleaned, 'all')) { const part = out.get(path); if (part !== undefined && tree !== cleaned.get(path)) out.set(path, { ...part, content: { kind: 'tree', tree } }) }
  const used = pruned(out, new Set(out.keys())), seen = reached(used)
  return new Map([...used].filter(([path]) => seen.has(path)))
}
const isPicture = (type: string): boolean => type.startsWith('image/')
export const coreProperties = (title: string): Element => element('cp:coreProperties', { 'xmlns:cp': 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties', 'xmlns:dc': 'http://purl.org/dc/elements/1.1/', 'xmlns:dcterms': 'http://purl.org/dc/terms/', 'xmlns:xsi': 'http://www.w3.org/2001/XMLSchema-instance' }, [element('dc:title', {}, [title])])

export const hasHiddenText = (doc: DocReader): boolean => doc.stories.some((s) => s.blocks.some((b) => idOf(b) !== undefined && [...everyElement(b)].some((e) => e.name === 'w:vanish' && isOn(e.attributes['w:val']))))
