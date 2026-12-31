import { Result, Schema } from 'effect'
import { giving, turnedInto, readAs } from '@office/core'
import type { Recorded } from '@office/core'
import {
  changeFor,
  readDeck,
  saveSnapshot,
  shapesOn,
  snapshotFor,
  valueAt,
  writeDeck,
  type DeckReader,
} from '@office/deck'
import { checkPackage, element, elementsOf, everyElement, OfficePackage, textOf, type Element } from '@office/ooxml'
import { withSlide } from './known-decks.ts'
import { asFile, filled, partsWith, type Asked } from './try-deck.ts'

export const secret = 'qxsecretzv'
const place = (x: number, y: number): string =>
  `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="1270000" cy="635000"/></a:xfrm>`
const box = (id: number, text: string, x: number, more = ''): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Box ${id}"${more}/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${place(x, 4_000_000)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`
const line = (id: number, from: number, to: number): string =>
  `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="Line ${id}"/><p:cNvCxnSpPr><a:stCxn id="${from}" idx="3"/><a:endCxn id="${to}" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr>${place(3_000_000, 4_000_000)}<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>`
const group = (id: number, inside: string): string =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="Group ${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9000000" cy="5000000"/><a:chOff x="0" y="0"/><a:chExt cx="9000000" cy="5000000"/></a:xfrm></p:grpSpPr>${inside}</p:grpSp>`
const hidden = ` hidden="1" descr="${secret}"`
export function markedDeck(): Uint8Array {
  const shapes = `${box(901, 'A\u{1F600}Be\u0301', 0)}${box(902, 'Two', 3_000_000)}${line(903, 901, 902)}${box(904, secret, 0, hidden)}${group(905, `${box(906, 'In', 0)}${box(907, secret, 2_000_000, hidden)}${box(908, 'Out', 4_000_000)}${line(909, 906, 908)}`)}`
  return saveSnapshot(
    readDeck(withSlide(asFile(filled().deck), 2, (xml) => xml.replace('</p:spTree>', `${shapes}</p:spTree>`))).deck,
  )
}

export interface DeckFault {
  readonly part: string
  readonly says: string
}
const treesOf = (deck: DeckReader) =>
  deck.slides.map(({ path }) => ({ part: path, tree: deck.tree(path) ?? element('p:sld') }))
function numbersOf(e: Element): readonly string[] {
  const inside = elementsOf(e).map(numbersOf)
  if (e.name === 'mc:AlternateContent')
    return inside.reduce((all, form) => [...all, ...form.filter((n) => !all.includes(n))], [])
  return [...(e.name === 'p:cNvPr' ? [e.attributes['id'] ?? ''] : []), ...inside.flat()]
}
const numbersTwice = (deck: DeckReader): readonly DeckFault[] =>
  treesOf(deck).flatMap(({ part, tree }) => {
    const numbers = numbersOf(tree)
    return numbers
      .filter((n, at) => numbers.indexOf(n) !== at)
      .map((n) => ({ part, says: `Two shapes have the number ${n}` }))
  })
function untied(deck: DeckReader): readonly DeckFault[] {
  return treesOf(deck).flatMap(({ part, tree }) => {
    const numbers = new Set(numbersOf(tree))
    return [...everyElement(tree)].flatMap((e) => {
      const to = e.attributes['id'] ?? ''
      return (e.name === 'a:stCxn' || e.name === 'a:endCxn') && !numbers.has(to)
        ? [{ part, says: `A line is tied to ${to}, which is not there` }]
        : []
    })
  })
}
const halfSigns = (deck: DeckReader): readonly DeckFault[] =>
  treesOf(deck).flatMap(({ part, tree }) =>
    shapesOn(tree).flatMap((s) =>
      /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/.test(textOf(s.element))
        ? [{ part, says: `There is half of a sign in ${s.name}` }]
        : [],
    ),
  )
function wrongLinks(deck: DeckReader): readonly DeckFault[] {
  return deck.margin.links
    .filter((l) => l.kind === 'derived_from' && l.state === 'current')
    .flatMap((link) => {
      const [home, holder] = link.at.split('/'),
        mark = link.at.slice(link.at.lastIndexOf('/') + 3),
        part = deck.slides.find((s) => s.id === home)?.path ?? '',
        shape = shapesOn(deck.tree(part)).find((s) => s.id === holder)?.element
      const shows = [...everyElement(shape ?? element('p:sp'))].filter(
          (e) => e.name === 'a:fld' && e.attributes['id']?.replace(/[^0-9A-F]/g, '').toLowerCase() === mark,
        ),
        address = deck.addressOf(link.at)
      if (shows.length === 0) return []
      return shows.length > 1 ||
        address === undefined ||
        textOf(shows[0]) !== link.shown ||
        valueAt(deck, address)?.shown[0]?.[0] !== link.shown
        ? [{ part, says: `The link at ${link.at} says ${link.shown}` }]
        : []
    })
}
function faultsIn(deck: DeckReader): readonly DeckFault[] {
  const whole = asFile(deck),
    clean = writeDeck(deck, { copy: 'clean' }).bytes,
    leaks = [snapshotFor(deck, 'viewer'), clean].flatMap((bytes) => partsWith(bytes, secret))
  const inFiles = [whole, clean]
    .flatMap((bytes) => checkPackage(OfficePackage.open(bytes)))
    .map(({ part, ...fault }) => ({ part, says: JSON.stringify(fault) }))
  return [
    ...numbersTwice(deck),
    ...untied(deck),
    ...halfSigns(deck),
    ...wrongLinks(deck),
    ...inFiles,
    ...leaks.map((part) => ({ part, says: 'A viewer gets hidden words' })),
  ]
}
const inWords = ({ part, says }: DeckFault): string => `${part}: ${says}`
export const wrongIn = (deck: DeckReader): readonly string[] => faultsIn(deck).map(inWords)

const Copied = giving({
  changes: Schema.Array(
    Schema.Union([
      giving({ kind: Schema.Literal('copyPart'), from: Schema.String, path: Schema.String }),
      turnedInto(Schema.Unknown, () => ({ kind: 'another change' as const })),
    ]),
  ),
})
export class FaultsSince {
  readonly #had = new Map<string, ReadonlySet<string>>()
  constructor(start: DeckReader) {
    for (const { part, says } of faultsIn(start)) this.#had.set(part, new Set([...(this.#had.get(part) ?? []), says]))
  }
  #copied(from: string, to: string): void {
    const had = this.#had.get(from)
    if (had !== undefined) this.#had.set(to, had)
  }
  readonly follow = (
    asked: Asked,
    change: Recorded,
    before: DeckReader['slides'],
    after: DeckReader['slides'],
  ): void => {
    for (const { recorded } of change.edits)
      for (const step of Result.getOrUndefined(readAs(Copied, recorded))?.changes ?? [])
        if (step.kind === 'copyPart') this.#copied(step.from, step.path)
    const source =
      asked.edit === 'duplicateSlide' ? before[Number(String(asked['slide']).replace('Slide ', '')) - 1] : undefined
    if (source !== undefined)
      for (const { path } of after) if (!before.some((s) => s.path === path)) this.#copied(source.path, path)
  }
  readonly in = (deck: DeckReader): readonly string[] =>
    faultsIn(deck)
      .filter(({ part, says }) => this.#had.get(part)?.has(says) !== true)
      .map(inWords)
}
export const leaked = (change: Recorded, deck: DeckReader): boolean =>
  JSON.stringify(changeFor(change, 'viewer', deck)).includes(secret)
