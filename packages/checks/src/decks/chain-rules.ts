import type { Recorded } from '@office/core'
import { changeFor, readDeck, saveSnapshot, shapesOn, snapshotFor, valueAt, writeDeck, type DeckReader } from '@office/deck'
import { checkPackage, everyElement, OfficePackage, textOf } from '@office/ooxml'
import { withSlide } from './known-decks.ts'
import { asFile, filled, partsWith } from './try-deck.ts'

export const secret = 'qxsecretzv'
const place = (x: number, y: number): string => `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="1270000" cy="635000"/></a:xfrm>`
const box = (id: number, text: string, x: number, more = ''): string => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Box ${id}"${more}/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${place(x, 4_000_000)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`
const line = (id: number, from: number, to: number): string => `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="Line ${id}"/><p:cNvCxnSpPr><a:stCxn id="${from}" idx="3"/><a:endCxn id="${to}" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr>${place(3_000_000, 4_000_000)}<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>`
const group = (id: number, inside: string): string => `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="Group ${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9000000" cy="5000000"/><a:chOff x="0" y="0"/><a:chExt cx="9000000" cy="5000000"/></a:xfrm></p:grpSpPr>${inside}</p:grpSp>`
const hidden = ` hidden="1" descr="${secret}"`
export function markedDeck(): Uint8Array {
  const shapes = `${box(901, 'A\u{1F600}Be\u0301', 0)}${box(902, 'Two', 3_000_000)}${line(903, 901, 902)}${box(904, secret, 0, hidden)}${group(905, `${box(906, 'In', 0)}${box(907, secret, 2_000_000, hidden)}${box(908, 'Out', 4_000_000)}${line(909, 906, 908)}`)}`
  return saveSnapshot(readDeck(withSlide(asFile(filled().deck), 2, (xml) => xml.replace('</p:spTree>', `${shapes}</p:spTree>`))).deck)
}

function numbersTwice(deck: DeckReader): readonly string[] {
  return deck.slides.flatMap((slide, i) => {
    const numbers = [...everyElement(deck.tree(slide.path) ?? { name: '', attributes: {}, children: [] })].flatMap((e) => (e.name === 'p:cNvPr' ? [e.attributes['id'] ?? ''] : []))
    return numbers.filter((n, at) => numbers.indexOf(n) !== at).map((n) => `Slide ${i + 1} has two shapes with the number ${n}`)
  })
}
function untied(deck: DeckReader): readonly string[] {
  return deck.slides.flatMap((slide, i) => {
    const all = [...everyElement(deck.tree(slide.path) ?? { name: '', attributes: {}, children: [] })], numbers = new Set(all.flatMap((e) => (e.name === 'p:cNvPr' ? [e.attributes['id']] : [])))
    return all.filter((e) => (e.name === 'a:stCxn' || e.name === 'a:endCxn') && !numbers.has(e.attributes['id'])).map((e) => `A line on slide ${i + 1} is tied to ${e.attributes['id'] ?? ''}, which is not there`)
  })
}
const halfSigns = (deck: DeckReader): readonly string[] => deck.slides.flatMap((slide, i) => shapesOn(deck.tree(slide.path)).flatMap((s) => (/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/.test(textOf(s.element)) ? [`Slide ${i + 1} has half of a sign in ${s.name}`] : [])))
function wrongLinks(deck: DeckReader): readonly string[] {
  return deck.margin.links.filter((l) => l.kind === 'derived_from' && l.state === 'current').flatMap((link) => {
    const [home, holder] = link.at.split('/'), mark = link.at.slice(link.at.lastIndexOf('/') + 3), slide = deck.slides.find((s) => s.id === home), shape = shapesOn(deck.tree(slide?.path ?? '')).find((s) => s.id === holder)?.element
    const shows = [...everyElement(shape ?? { name: '', attributes: {}, children: [] })].filter((e) => e.name === 'a:fld' && e.attributes['id']?.replace(/[^0-9A-F]/g, '').toLowerCase() === mark), address = deck.addressOf(link.at)
    if (shows.length === 0) return []
    return shows.length > 1 || address === undefined || textOf(shows[0]) !== link.shown || valueAt(deck, address)?.shown[0]?.[0] !== link.shown ? [`The link at ${address ?? link.at} says ${link.shown}`] : []
  })
}
export function wrongIn(deck: DeckReader): readonly string[] {
  const whole = asFile(deck), clean = writeDeck(deck, { copy: 'clean' }).bytes, leaks = [snapshotFor(deck, 'viewer'), clean].flatMap((bytes) => partsWith(bytes, secret))
  return [...numbersTwice(deck), ...untied(deck), ...halfSigns(deck), ...wrongLinks(deck), ...[whole, clean].flatMap((bytes) => checkPackage(OfficePackage.open(bytes)).map((f) => JSON.stringify(f))), ...leaks.map((path) => `A viewer gets hidden words in ${path}`)]
}
export const leaked = (change: Recorded, deck: DeckReader): boolean => JSON.stringify(changeFor(change, 'viewer', deck)).includes(secret)
