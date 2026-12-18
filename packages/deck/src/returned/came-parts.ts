import { UserText, type Context } from '@office/core'
import { bytesOfText, type Element } from '@office/ooxml'
import { addingPart, type DeckChange } from '../model/changes.ts'
import { carryParts, ownedBy } from '../model/carry.ts'
import type { DeckReader } from '../model/deck.ts'
import { contentMark } from '../model/encoding.ts'
import { bytesPart, withRenamedTargets, type Part } from '../model/parts.ts'
import { changeReferences, readReference, referenceTo } from '../model/relations.ts'
import { meaning } from './same-meaning.ts'

const arriving = 'came:', whole = /presentationml\.(slide|slideLayout|slideMaster|notesSlide|notesMaster)\+xml/, media = /^(image|audio|video)\//
export const isArriving = (target: string): boolean => target.startsWith(arriving)
export const arrivingPath = (target: string): string => (isArriving(target) ? target.slice(arriving.length) : target)

class PartMarks {
  readonly #deck: DeckReader
  readonly #known = new Map<string, string>()
  constructor(deck: DeckReader) { this.#deck = deck }
  readonly of = (path: string, above: readonly string[] = []): string => {
    const known = this.#known.get(path), part = this.#deck.part(path)
    if (known !== undefined) return known
    if (part === undefined || above.includes(path)) return 'none'
    if (whole.test(part.type)) return `whole ${part.type}`
    const mark = this.#made(path, part, [...above, path])
    this.#known.set(path, mark)
    return mark
  }
  #made(path: string, part: Part, above: readonly string[]): string {
    if (part.content.kind === 'bytes' && !part.type.endsWith('xml') || /vmlDrawing/.test(part.type)) return part.content.kind === 'bytes' ? `${part.content.bytes.length} ${contentMark(part.content.bytes)}` : path
    const tree = this.#deck.tree(path)
    if (tree === undefined) return 'empty'
    const told = changeReferences(tree, (value) => { const r = readReference(value); return r === undefined || r.external ? value : referenceTo(r.type, this.of(r.target, above)) })
    return contentMark(bytesOfText(meaning(told)))
  }
}

export interface Brought { readonly tree: Element; readonly changes: readonly DeckChange[] }
export class CameParts {
  readonly came: DeckReader
  readonly #mine: DeckReader
  readonly #ids: Pick<Context, 'ids'>
  readonly #marks: PartMarks
  readonly #same = new Map<string, string>()
  readonly #slides: ReadonlyMap<string, string>
  readonly #brought = new Map<string, { readonly path: string; readonly changes: readonly DeckChange[] }>()
  constructor(mine: DeckReader, gave: DeckReader, came: DeckReader, slides: ReadonlyMap<string, string>, ids: Pick<Context, 'ids'>) {
    this.came = came
    this.#mine = mine
    this.#ids = ids
    this.#slides = slides
    this.#marks = new PartMarks(came)
    const gaveMarks = new PartMarks(gave)
    for (const slide of gave.slides) for (const target of ownedBy(gave.tree(slide.path) ?? { name: '', attributes: {}, children: [] })) if (!whole.test(gave.part(target)?.type ?? '')) {
      const mark = gaveMarks.of(target)
      if (!this.#same.has(mark) && mine.part(target) !== undefined) this.#same.set(mark, target)
    }
  }
  readonly markOf = (target: string): string => (isArriving(target) ? this.#marks.of(arrivingPath(target)) : target)
  readonly inOurTerms = (tree: Element): Element => changeReferences(tree, (value) => {
    const r = readReference(value)
    if (r === undefined || r.external) return value
    const slide = this.#slides.get(r.target)
    if (slide !== undefined) return referenceTo(r.type, slide)
    return referenceTo(r.type, this.#same.get(this.#marks.of(r.target)) ?? `${arriving}${r.target}`)
  })
  readonly bring = (tree: Element): Brought => {
    const renamed = new Map<string, string>(), changes: DeckChange[] = []
    for (const target of ownedBy(tree)) if (isArriving(target)) {
      const brought = this.#bringOne(arrivingPath(target))
      renamed.set(target, brought.path)
      changes.push(...brought.changes)
    }
    return { tree: renamed.size === 0 ? tree : withRenamedTargets(tree, renamed), changes }
  }
  #bringOne(path: string): { readonly path: string; readonly changes: readonly DeckChange[] } {
    const part = this.came.part(path), known = this.#brought.get(path)
    if (known !== undefined) return known
    if (part === undefined) return { path, changes: [] }
    const made = media.test(part.type) && part.content.kind === 'bytes' ? this.#picture(path, part.type, part.content.bytes) : undefined
    if (made !== undefined) { this.#brought.set(path, made); return made }
    const carried = carryParts(this.came, this.#mine, [path], this.#ids)
    return { path: carried.renamed.get(path) ?? path, changes: carried.changes }
  }
  #picture(path: string, type: string, bytes: Uint8Array): { readonly path: string; readonly changes: readonly DeckChange[] } {
    const ending = path.includes('.') ? path.slice(path.lastIndexOf('.') + 1) : 'bin', name = `ppt/media/${contentMark(bytes)}.${ending}`
    return { path: name, changes: this.#mine.part(name) === undefined ? [addingPart(UserText.parse(name), bytesPart(type, bytes))] : [] }
  }
}
