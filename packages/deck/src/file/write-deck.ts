import type { PictureCutter } from '@office/draw'
import { child, element, elementsOf, isElement, readXml, relationsPath, relativePath, withAttributes, withChild, withChildren, without, OfficePackage, bytesOfText, textOfBytes, writeXml, type Element } from '@office/ooxml'
import type { DeckReader } from '../model/deck.ts'
import { bytesPart, treeOf, treePart, withTree, writtenPart, type Part } from '../model/parts.ts'
import { order } from '../model/order.data.ts'
import { positioned } from '../model/moving.ts'
import { putPiece } from '../model/pieces.ts'
import { withScale, type TextFit } from '../model/read-body.ts'
import { changeShape } from '../model/shape-tree.ts'
import { readReference, referenceTo, referencesIn, relationTypes, type PartRelation } from '../model/relations.ts'
import type { SlideEntry } from '../model/slides.ts'
import { cleanPart, cleanPictures, cleanRoot } from './clean-copy.ts'
import { ownSettings, ownText, ownTree } from './own-data.ts'
import { contentTypes, rootPart } from './read-deck.ts'

export interface WriteChoice { readonly copy: 'full' | 'clean'; readonly fits?: readonly TextFit[] | undefined; readonly cut?: PictureCutter | undefined }
const sectionsUri = '{521415D9-36F7-43E2-AB2F-B90AF26B5E84}', sectionsName = 'http://schemas.microsoft.com/office/powerpoint/2010/main'

function slideNumbers(slides: readonly SlideEntry[]): ReadonlyMap<string, number> {
  const taken = new Set(slides.flatMap((s) => (s.number === undefined ? [] : [Number(s.number)])))
  let next = Math.max(255, ...taken) + 1
  return new Map(slides.map((s) => [s.id, s.number ?? next++]))
}
function withSections(tree: Element, deck: DeckReader, numbers: ReadonlyMap<string, number>): Element {
  const extensions = elementsOf(tree).find((e) => e.name === 'p:extLst')
  const others = extensions === undefined ? [] : elementsOf(extensions).filter((e) => e.attributes['uri'] !== sectionsUri)
  if (deck.sections.length === 0) return extensions === undefined || others.length === elementsOf(extensions).length ? tree : others.length === 0 ? without(tree, 'p:extLst') : withChild(tree, withChildren(extensions, others), order.presentation)
  const before = extensions === undefined ? [] : elementsOf(extensions).flatMap(elementsOf).filter((e) => e.name === 'p14:sectionLst').flatMap(elementsOf)
  const slidesOf = (id: string): readonly string[] => deck.slides.filter((s) => s.section === id).map((s) => String(numbers.get(s.id)))
  const same = before.length === deck.sections.length && before.every((e, i) => e.attributes['id'] === deck.sections[i]?.id && e.attributes['name'] === deck.sections[i]?.name && elementsOf(e).filter((l) => l.name === 'p14:sldIdLst').flatMap(elementsOf).map((x) => x.attributes['id']).join() === slidesOf(e.attributes['id'] ?? '').join())
  if (same) return tree
  const list = element('p14:sectionLst', { 'xmlns:p14': sectionsName }, deck.sections.map((section) => element('p14:section', { name: section.name, id: section.id }, [
    element('p14:sldIdLst', {}, slidesOf(section.id).map((id) => element('p14:sldId', { id }))),
  ])))
  const ext = element('p:ext', { uri: sectionsUri }, [list])
  const whole = elementsOf(tree).some((e) => e.name === 'p:notesSz') ? tree : withChild(tree, element('p:notesSz', { cx: 6_858_000, cy: 9_144_000 }), order.presentation)
  return withChild(whole, withChildren(extensions ?? element('p:extLst'), extensions === undefined ? [ext] : elementsOf(extensions).some((e) => e.attributes['uri'] === sectionsUri) ? elementsOf(extensions).map((e) => (e.attributes['uri'] === sectionsUri ? ext : e)) : [ext, ...others]), order.presentation)
}
function mainTree(deck: DeckReader, numbers: ReadonlyMap<string, number>): Element {
  const tree = deck.tree(deck.main) ?? element('p:presentation'), list = elementsOf(tree).find((e) => e.name === 'p:sldIdLst')
  const known = new Map((list === undefined ? [] : elementsOf(list)).flatMap((e) => { const r = readReference(e.attributes['r:id']); return r === undefined ? [] : [[r.target, e] as const] }))
  const ids = deck.slides.map((s) => known.get(s.path) ?? element('p:sldId', { id: numbers.get(s.id), 'r:id': referenceTo(relationTypes.slide, s.path) }))
  const now = list === undefined ? [] : elementsOf(list).filter((e) => e.name === 'p:sldId')
  if (ids.length === now.length && ids.every((e, i) => e === now[i])) return withoutLostSlides(withSections(tree, deck, numbers), deck)
  const rest = list === undefined ? [] : elementsOf(list).filter((e) => e.name !== 'p:sldId')
  const next = ids.length === 0 ? without(tree, 'p:sldIdLst') : withChild(tree, withChildren(list ?? element('p:sldIdLst'), [...ids, ...rest]), order.presentation)
  return withoutLostSlides(withSections(next, deck, numbers), deck)
}
function withoutLostSlides(tree: Element, deck: DeckReader): Element {
  const here = new Set<string>(deck.slides.map((s) => s.path))
  const shows = elementsOf(tree).find((e) => e.name === 'p:custShowLst')
  return shows === undefined ? tree : withChild(tree, withChildren(shows, elementsOf(shows).map((show) => withChildren(show, show.children.map((c) => (!isElement(c) || c.name !== 'p:sldLst' ? c : withChildren(c, elementsOf(c).filter((s) => here.has(readReference(s.attributes['r:id'])?.target ?? '')))))))), order.presentation)
}
function withFits(tree: Element, fits: readonly TextFit[]): Element {
  return fits.reduce((now, { shape, scale, position }) => changeShape(now, shape, (e) => {
    const body = child(e, 'p:txBody'), settings = child(body, 'a:bodyPr')
    if (position !== undefined) return positioned(e, position)
    return body === undefined || settings === undefined ? e : putPiece(e, 'text', element('piece', {}, [withChild(body, withScale(settings, scale), order.textBody)]))
  }), tree)
}
const jumps: readonly string[] = ['a:hlinkClick', 'a:hlinkMouseOver', 'a:hlinkHover']
function withoutDeadJumps(tree: Element, gone: (path: string) => boolean): Element {
  const dead = (e: Element): boolean => { const r = jumps.includes(e.name) ? readReference(e.attributes['r:id']) : undefined; return r !== undefined && !r.external && gone(r.target) }
  const walk = (e: Element): Element => {
    const children = e.children.filter((c) => !isElement(c) || !dead(c)).map((c) => (isElement(c) ? walk(c) : c))
    return children.length === e.children.length && children.every((c, i) => c === e.children[i]) ? e : withChildren(e, children)
  }
  return walk(tree)
}

function composed(deck: DeckReader, choice: WriteChoice): ReadonlyMap<string, Part> {
  const pictures = cleanPictures(choice.cut), made = new Map<string, Part>(), written = new Map<string, Part>(), numbers = slideNumbers(deck.slides), here = new Set<string>(deck.slides.map((s) => s.path)), fits = new Map<string, readonly TextFit[]>(deck.slides.map((s) => [s.path, (choice.fits ?? []).filter((f) => f.slide === s.id)]))
  const main = deck.part(deck.main), clean = choice.copy === 'clean', core = deck.related(rootPart, 'core-properties')
  if (main === undefined) throw new Error('This deck has no main part')
  const mainPart = withTree(main, mainTree(deck, numbers))
  made.set(deck.main, mainPart)
  if (clean) {
    const { root, core: title, corePath } = cleanRoot(deck)
    made.set(rootPart, root)
    made.set(corePath, title)
  } else for (const [path, part] of ownParts(deck, mainPart, (id) => numbers.get(id) ?? 0)) made.set(path, part)
  const slideKind = (path: string): boolean => /presentationml\.slide\+xml/.test(deck.part(path)?.type ?? ''), gone = (path: string): boolean => slideKind(path) && !here.has(path) && (clean || deck.part(path)?.loose !== true)
  const finished = (path: string): Part | undefined => {
    const picture = pictures.made.get(path)
    if (picture !== undefined) return bytesPart(picture.type, picture.bytes)
    const first = made.get(path) ?? deck.part(path)
    if (first === undefined || (clean && path !== deck.main && made.has(path))) return first
    const titled = path === core && !clean && deck.title !== deck.savedTitle ? withTitle(first, deck.title) : first
    const linksAway = titled.relations.some((r) => gone(r.target)) || (titled.content.kind === 'tree' && referencesIn(titled.content.tree).some((r) => gone(r.target)))
    const part = linksAway ? withTree(titled, withoutDeadJumps(treeOf(titled), gone)) : titled, texts = fits.get(path) ?? []
    const fitted = texts.length === 0 ? part : withTree(part, withFits(treeOf(part), texts))
    return clean ? cleanPart(fitted, deck, pictures) : fitted
  }
  const waiting = [rootPart]
  for (let path = waiting.pop(); path !== undefined; path = waiting.pop()) {
    const part = written.has(path) ? undefined : finished(path)
    if (part === undefined) continue
    written.set(path, part)
    for (const target of targetsOf(part)) if (!written.has(target) && !gone(target)) waiting.push(target)
  }
  if (!clean) for (const path of deck.paths) { const part = deck.part(path); if (part?.loose === true && !written.has(path)) written.set(path, part) }
  return written
}
function ownParts(deck: DeckReader, main: Part, numberOf: (id: string) => number): readonly (readonly [string, Part])[] {
  const own = ownText(deck, numberOf)
  if (own === undefined) return []
  const free = (pattern: string): string => { let n = 1; while (deck.part(pattern.replace('#', String(n))) !== undefined) n++; return pattern.replace('#', String(n)) }
  const data = free('customXml/item#.xml'), settings = free('customXml/itemProps#.xml')
  return [
    [data, treePart('application/xml', ownTree(own), [{ id: 'rId1', type: relationTypes.customXmlSettings, target: settings, external: false, referenced: false }])],
    [settings, treePart('application/vnd.openxmlformats-officedocument.customXmlProperties+xml', ownSettings())],
    [deck.main, { ...main, relations: [{ id: freeId(main.relations), type: relationTypes.customXml, target: data, external: false, referenced: false }, ...main.relations] }],
  ]
}
export const targetsOf = (part: Part): readonly string[] => [...part.relations.filter((r) => !r.external && (part.content.kind === 'bytes' || !r.referenced)).map((r) => r.target), ...(part.content.kind === 'tree' ? referencesIn(part.content.tree).filter((r) => !r.external).map((r) => r.target) : [])]
function freeId(relations: readonly PartRelation[]): string { let id = 'rIdOffice'; while (relations.some((r) => r.id === id)) id = `${id}1`; return id }
function withTitle(part: Part, title: string): Part {
  const tree = treeOf(part), next = element('dc:title', { 'xmlns:dc': tree.attributes['xmlns:dc'] === undefined ? 'http://purl.org/dc/elements/1.1/' : undefined }, [title])
  return withTree(part, withChildren(tree, [...tree.children.filter((c) => !isElement(c) || c.name !== 'dc:title'), next]))
}

const relationsTree = (path: string, relations: readonly PartRelation[]): Element => element('Relationships', { xmlns: 'http://schemas.openxmlformats.org/package/2006/relationships' }, relations.map((r) =>
  element('Relationship', { Id: r.id, Type: r.type, Target: r.external ? r.target : path === '' ? r.target : relativePath(path, r.target), TargetMode: r.external ? 'External' : undefined })))
const sameRelations = (a: readonly PartRelation[], b: readonly PartRelation[]): boolean => a.length === b.length && a.every((r, i) => { const s = b[i]; return s !== undefined && r.id === s.id && r.type === s.type && r.target === s.target })

function declaredTypes(deck: DeckReader, written: ReadonlyMap<string, Part>, files: readonly string[]): Uint8Array {
  const before = deck.part(contentTypes), original = before?.content.kind === 'bytes' ? before.content.bytes : undefined
  const tree = original === undefined ? element('Types', { xmlns: 'http://schemas.openxmlformats.org/package/2006/content-types' }) : readXml(textOfBytes(original))
  const defaults = new Map(elementsOf(tree).filter((e) => e.name === 'Default').map((e) => [(e.attributes['Extension'] ?? '').toLowerCase(), e.attributes['ContentType'] ?? '']))
  const own = new Map(elementsOf(tree).filter((e) => e.name === 'Override').map((e) => [(e.attributes['PartName'] ?? '').toLowerCase(), e]))
  const here = new Set([...written.keys(), ...files].map((p) => `/${p}`.toLowerCase())), added: Element[] = []
  if (!defaults.has('rels') && files.some((p) => p.endsWith('.rels') && !own.has(`/${p}`.toLowerCase()))) { defaults.set('rels', 'application/vnd.openxmlformats-package.relationships+xml'); added.push(element('Default', { Extension: 'rels', ContentType: 'application/vnd.openxmlformats-package.relationships+xml' })) }
  const changed = new Map<string, string>()
  for (const [path, part] of written) {
    if (path === rootPart || path === contentTypes) continue
    const name = `/${path}`.toLowerCase(), ending = path.slice(path.lastIndexOf('.') + 1).toLowerCase(), declared = own.get(name)?.attributes['ContentType'] ?? defaults.get(ending) ?? ''
    if (declared === part.type) continue
    if (own.has(name)) { changed.set(name, part.type); continue }
    if (!defaults.has(ending) && ending !== 'xml' && !path.slice(path.lastIndexOf('/') + 1).startsWith('.')) { defaults.set(ending, part.type); added.push(element('Default', { Extension: ending, ContentType: part.type })) }
    else added.push(element('Override', { PartName: `/${path}`, ContentType: part.type }))
  }
  const kept = elementsOf(tree).filter((e) => e.name !== 'Override' || here.has((e.attributes['PartName'] ?? '').toLowerCase()))
  if (original !== undefined && added.length === 0 && changed.size === 0 && kept.length === elementsOf(tree).length) return original
  const renamed = kept.map((e) => { const next = changed.get((e.attributes['PartName'] ?? '').toLowerCase()); return next === undefined ? e : withAttributes(e, { ContentType: next }) })
  return bytesOfText(writeXml(withChildren(tree, [...renamed.filter((e) => e.name === 'Default'), ...added.filter((e) => e.name === 'Default'), ...renamed.filter((e) => e.name !== 'Default'), ...added.filter((e) => e.name !== 'Default')])))
}

const stale: readonly string[] = ['HeadingPairs', 'TitlesOfParts', 'Slides', 'Words', 'Paragraphs', 'Notes', 'HiddenSlides']
function withoutOldTitles(files: ReadonlyMap<string, Uint8Array>, deck: DeckReader, parts: ReadonlyMap<string, Part>): ReadonlyMap<string, Uint8Array> {
  const about = deck.related(rootPart, 'extended-properties'), before = about === undefined ? undefined : files.get(about)
  if (about === undefined || before === undefined) return files
  const list = elementsOf(elementsOf(deck.tree(deck.main) ?? element('p:presentation')).find((e) => e.name === 'p:sldIdLst') ?? element('p:sldIdLst')).map((e) => readReference(e.attributes['r:id'])?.target)
  const same = list.length === deck.slides.length && deck.slides.every((s, i) => { const content = parts.get(s.path)?.content; return s.path === list[i] && (content?.kind !== 'tree' || files.get(s.path) === content.original) })
  const tree = readXml(textOfBytes(before))
  return same ? files : new Map([...files, [about, bytesOfText(writeXml(withChildren(tree, tree.children.filter((c) => !isElement(c) || !stale.includes(c.name)))))]])
}

export function writeDeck(deck: DeckReader, choice: WriteChoice = { copy: 'full' }): { readonly bytes: Uint8Array } {
  const parts = composed(deck, choice), files = new Map<string, Uint8Array>()
  for (const path of [...parts.keys()].sort()) {
    const part = parts.get(path)
    if (part === undefined || path === contentTypes) continue
    const { bytes, relations } = writtenPart(part)
    if (path !== rootPart) files.set(path, bytes)
    const before = deck.part(path)
    if (before?.relationsFile !== undefined && sameRelations(relations, before.relations)) files.set(relationsPath(path), before.relationsFile)
    else if (relations.length > 0) files.set(relationsPath(path), bytesOfText(writeXml(relationsTree(path, relations))))
  }
  files.set(contentTypes, declaredTypes(deck, parts, [...files.keys()]))
  return { bytes: new OfficePackage(choice.copy === 'full' ? withoutOldTitles(files, deck, parts) : files).save() }
}
