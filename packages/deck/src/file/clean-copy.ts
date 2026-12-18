import { mayOpen, showsPictureOrHides, ShownPictures, type PictureCutter } from '@office/draw'
import { child, element, elementsOf, everyElement, isElement, withAttributes, withChildren, type Element, type Node } from '@office/ooxml'
import type { DeckReader } from '../model/deck.ts'
import { putPiece } from '../model/pieces.ts'
import { treeOf, treePart, withTree, type Part } from '../model/parts.ts'
import { ownId } from '../model/names.ts'
import { kindOfRelation, readReference, referenceTo, relationTypes, type PartRelation } from '../model/relations.ts'
import { aboutShape } from '../model/shape-tree.ts'
import { isSilent, withoutUnseen } from '../model/shown-shapes.ts'

const allowed = /^image\/|\.presentationml\.(presentation|slide|slideLayout|slideMaster|slideshow|template|tableStyles)(\.main)?\+xml$|\.drawingml\.(chart|diagram\w+)\+xml$|\.theme(Override)?\+xml$|ms-office\.(chartex|chartstyle|chartcolorstyle|drawingml\.diagramDrawing)\+xml$|ms-powerpoint\.(presentation|slideshow|template)\.macroEnabled\.main\+xml$/
const keptExtensions: ReadonlySet<string> = new Set(['{96DAC541-7B7A-43D3-8B79-37D633B846F1}', '{0D108BD9-81ED-4DB2-BD59-A6C34878D82A}', '{9D8B030D-6E8A-4147-A177-3AD203B41FA5}', '{521415D9-36F7-43E2-AB2F-B90AF26B5E84}', '{02D57815-91ED-43cb-92C2-25804820EDAC}', '{CE6537A1-D6FC-4f65-9D91-7224C49458BB}'])
const leftOut: ReadonlySet<string> = new Set(['c:externalData', 'c:userShapes', 'cx:externalData', 'p:custDataLst', 'p:controls', 'p:notesMasterIdLst', 'p:handoutMasterIdLst', 'p:embeddedFontLst', 'p:modifyVerifier', 'p:smartTags', 'p:custShowLst', 'a:audioCd', 'a:wavAudioFile', 'a:audioFile', 'a:videoFile', 'a:quickTimeFile', 'a:snd', 'p:snd', 'p:sndAc'])

export const mayGo = (type: string): boolean => allowed.test(type)

const mayStay = (e: Element): boolean => !leftOut.has(e.name) && (!e.name.endsWith(':ext') || e.attributes['uri'] === undefined || keptExtensions.has(e.attributes['uri']))
const openKinds: ReadonlySet<string> = new Set(['image', 'slide', 'chart', 'slideLayout'])
export const isClean = (tree: Element): boolean => [...everyElement(tree)].every((e) => mayStay(e) && !showsPictureOrHides(e) && !isSilent(e) && e.name !== 'mc:AlternateContent' && e.name !== 'p:oleObj' && Object.entries(e.attributes).every(([name, value]) => {
  const r = name.startsWith('r:') ? readReference(value) : undefined
  return r === undefined || (r.external ? kindOfRelation(r.type) === 'hyperlink' && mayOpen(r.target) : openKinds.has(kindOfRelation(r.type)))
}))

function shownObject(e: Element): Element {
  for (const inside of everyElement(e)) if (inside.name === 'p:oleObj' || inside.name === 'p:control') {
    const picture = elementsOf(inside).find((c) => c.name === 'p:pic')
    if (picture !== undefined) return picture
  }
  return e
}
function standIn(object: Element, shown: Element): Element {
  const about = aboutShape(object), transform = child(object, 'p:xfrm'), named = withChildren(shown, shown.children.map((c) => (!isElement(c) || !c.name.startsWith('p:nv') || about === undefined ? c : withChildren(c, c.children.map((d) => (isElement(d) && d.name === 'p:cNvPr' ? about : d))))))
  const placed = transform === undefined || shown.name === 'p:graphicFrame' ? named : putPiece(named, 'position', element('piece', {}, [transform]))
  return withAttributes(placed, { [ownId]: object.attributes[ownId] })
}
function cleaned(root: Element, deck: DeckReader): Element {
  const good = (value: string): boolean => {
    const r = readReference(value)
    return r === undefined || (r.external ? kindOfRelation(r.type) === 'hyperlink' && mayOpen(r.target) : mayGo(deck.part(r.target)?.type ?? ''))
  }
  const walk = (e: Element): readonly Element[] => {
    if (!mayStay(e)) return []
    if (e.name === 'mc:AlternateContent') {
      const fallback = elementsOf(e).find((c) => c.name === 'mc:Fallback')
      const inside = fallback === undefined ? [] : elementsOf(fallback).flatMap((c) => walk(shownObject(c)))
      const choice = elementsOf(e).find((c) => c.name === 'mc:Choice'), chosen = choice === undefined ? [] : elementsOf(choice).flatMap(walk)
      const hidden = [...everyElement(e)].some((c) => c.name === 'p:oleObj' || c.name === 'p:contentPart' || c.name === 'p:control')
      return hidden ? inside.map((c, i) => (i === 0 ? standIn(e, c) : c)) : [withChildren(e, elementsOf(e).map((c) => withChildren(c, c.name === 'mc:Choice' && c === choice ? chosen : c.name === 'mc:Fallback' ? inside : elementsOf(c).flatMap(walk))))]
    }
    const object = e.name === 'p:graphicFrame' ? shownObject(e) : e
    if (object !== e) return walk(standIn(e, object))
    const bad = Object.entries(object.attributes).filter(([name, value]) => name.startsWith('r:') && !good(value)).map(([name]) => name)
    if (bad.length > 0 && object.name !== 'a:blip') return []
    const own = bad.length === 0 ? object : withAttributes(object, Object.fromEntries(bad.map((name) => [name, undefined])))
    const children = own.children.flatMap((c): readonly Node[] => (isElement(c) ? walk(c) : [c]))
    if (children.length === 0 && own.children.length > 0 && own.name.endsWith(':extLst')) return []
    return [children.length === own.children.length && children.every((c, i) => c === own.children[i]) ? own : withChildren(own, children)]
  }
  return walk(root)[0] ?? root
}
const hasTarget = (e: Element): boolean => [...everyElement(e)].some((x) => Object.entries(x.attributes).some(([name, value]) => name.startsWith('r:') && readReference(value) !== undefined))

const isPicture = (type: string): boolean => type.startsWith('image/')
const bytesAt = (deck: DeckReader, value: string): Uint8Array | undefined => { const r = readReference(value), its = r === undefined || r.external ? undefined : deck.part(r.target)?.content; return its?.kind === 'bytes' ? its.bytes : undefined }
const numbersOf = (tree: Element): ReadonlySet<string> => new Set([...everyElement(tree)].flatMap((e) => (e.name.endsWith(':cNvPr') ? [e.attributes['id'] ?? ''] : [])))
function withoutLostTiming(tree: Element): Element {
  const here = numbersOf(tree)
  return withChildren(tree, tree.children.filter((c) => !isElement(c) || c.name !== 'p:timing' || [...everyElement(c)].every((e) => e.attributes['spid'] === undefined || here.has(e.attributes['spid']))))
}
export const cleanPictures = (cut?: PictureCutter): ShownPictures => new ShownPictures('ppt/media', cut)
export function cleanPart(part: Part, deck: DeckReader, pictures: ShownPictures): Part | undefined {
  if (!mayGo(part.type)) return undefined
  const type = part.type.replace(/^application\/vnd\.ms-powerpoint\.(\w+)\.macroEnabled\.main\+xml$/, 'application/vnd.openxmlformats-officedocument.presentationml.$1.main+xml')
  if (!part.type.endsWith('xml') || part.type === 'image/svg+xml') return { ...part, type, relations: [] }
  const whole = treeOf(part), tree = /^p:sld(?:Layout|Master)?$/.test(whole.name) ? withoutUnseen(whole, deck.size) : whole, still = tree.name === 'p:sld' ? withChildren(tree, tree.children.filter((c) => !isElement(c) || c.name !== 'p:timing' || !hasTarget(c))) : tree
  const shown = pictures.shown(cleaned(still, deck), (value) => bytesAt(deck, value), (path) => referenceTo(relationTypes.image, path)), next = withTree(part, tree.name === 'p:sld' ? withoutLostTiming(shown) : shown), relations = next.relations.filter((r) => r.referenced || (!r.external && kindOfRelation(r.type) !== 'slide' && !isPicture(deck.part(r.target)?.type ?? '') && mayGo(deck.part(r.target)?.type ?? '')))
  return { ...next, type, relations, content: next.content.kind === 'tree' ? { ...next.content, original: undefined } : next.content }
}
export function cleanRoot(deck: DeckReader): { readonly root: Part; readonly core: Part; readonly corePath: string } {
  const corePath = 'docProps/core.xml', relation = (id: string, type: string, target: string): PartRelation => ({ id, type, target, external: false, referenced: false })
  const core = treePart('application/vnd.openxmlformats-package.core-properties+xml', element('cp:coreProperties', { 'xmlns:cp': 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties', 'xmlns:dc': 'http://purl.org/dc/elements/1.1/' }, [element('dc:title', {}, [deck.title])]))
  return { root: { type: '', relations: [relation('rId1', relationTypes.presentation, deck.main), relation('rId2', relationTypes.coreProperties, corePath)], content: { kind: 'bytes', bytes: new Uint8Array() }, loose: false }, core, corePath }
}
