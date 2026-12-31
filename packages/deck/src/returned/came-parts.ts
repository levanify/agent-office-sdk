import { Schema } from 'effect'
import { UserText, type Context } from '@office/core'
import { bytesOfText, type Element } from '@office/ooxml'
import { addingPart, type DeckChange } from '../model/changes.ts'
import { carryParts, ownedBy } from '../model/carry.ts'
import type { DeckReader } from '../model/deck.ts'
import { contentMark } from '../model/encoding.ts'
import { bytesPart, withRenamedTargets, type Part } from '../model/parts.ts'
import { changeReferences, readReference, referenceTo } from '../model/relations.ts'
import { meaning } from './same-meaning.ts'

const arriving = 'came:',
  whole = /presentationml\.(slide|slideLayout|slideMaster|notesSlide|notesMaster)\+xml/,
  media = /^(image|audio|video)\//
const isArriving = (target: string): boolean => target.startsWith(arriving)
const arrivingPath = (target: string): string => (isArriving(target) ? target.slice(arriving.length) : target)

class PartMarks {
  readonly #deck: DeckReader
  readonly #known = new Map<string, string>()
  constructor(deck: DeckReader) {
    this.#deck = deck
  }
  readonly of = (path: string, above: readonly string[] = []): string => {
    const known = this.#known.get(path),
      part = this.#deck.part(path)
    if (known !== undefined) return known
    if (part === undefined || above.includes(path)) return 'none'
    if (whole.test(part.type)) return `whole ${part.type}`
    const mark = this.#made(path, part, [...above, path])
    this.#known.set(path, mark)
    return mark
  }
  #made(path: string, part: Part, above: readonly string[]): string {
    if ((part.content.kind === 'bytes' && !part.type.endsWith('xml')) || /vmlDrawing/.test(part.type))
      return part.content.kind === 'bytes' ? `${part.content.bytes.length} ${contentMark(part.content.bytes)}` : path
    const tree = this.#deck.tree(path)
    if (tree === undefined) return 'empty'
    const told = changeReferences(tree, (value) => {
      const r = readReference(value)
      return r === undefined || r.external ? value : referenceTo(r.type, this.of(r.target, above))
    })
    return contentMark(bytesOfText(meaning(told)))
  }
}

const trailing = 64
const picturesIn = (deck: DeckReader, path: string): Uint8Array | undefined => {
  const part = deck.part(path)
  return part?.content.kind === 'bytes' && part.type.startsWith('image/') ? part.content.bytes : undefined
}
const startsAlike = (a: Uint8Array, b: Uint8Array): boolean => {
  const size = Math.min(a.length, b.length)
  for (let i = 0; i < size; i++) if (a[i] !== b[i]) return false
  return size > 32
}
export interface Brought {
  readonly tree: Element
  readonly changes: readonly DeckChange[]
}
export class CameParts {
  readonly came: DeckReader
  readonly #mine: DeckReader
  readonly #ids: Pick<Context, 'ids'>
  readonly #marks: PartMarks
  readonly #gaveMarks: PartMarks
  readonly #same = new Map<string, string>()
  readonly #gave: DeckReader
  readonly #slides: ReadonlyMap<string, string>
  readonly #brought = new Map<string, { readonly path: string; readonly changes: readonly DeckChange[] }>()
  constructor(
    mine: DeckReader,
    gave: DeckReader,
    came: DeckReader,
    slides: ReadonlyMap<string, string>,
    ids: Pick<Context, 'ids'>,
  ) {
    this.came = came
    this.#mine = mine
    this.#gave = gave
    this.#ids = ids
    this.#slides = slides
    this.#marks = new PartMarks(came)
    this.#gaveMarks = new PartMarks(gave)
    for (const slide of gave.slides)
      for (const target of ownedBy(gave.tree(slide.path) ?? { name: '', attributes: {}, children: [] }))
        if (!whole.test(gave.part(target)?.type ?? '')) {
          const mark = this.#gaveMarks.of(target)
          if (!this.#same.has(mark)) this.#same.set(mark, target)
        }
  }
  readonly markOf = (target: string): string => (isArriving(target) ? this.#marks.of(arrivingPath(target)) : target)
  readonly inOurTerms = (tree: Element): Element =>
    changeReferences(tree, (value) => {
      const r = readReference(value)
      if (r === undefined || r.external) return value
      const slide = this.#slides.get(r.target)
      if (slide !== undefined) return referenceTo(r.type, slide)
      return referenceTo(
        r.type,
        this.#same.get(this.#marks.of(r.target)) ?? this.#cutShort(r.target) ?? `${arriving}${r.target}`,
      )
    })
  #cutShort(path: string): string | undefined {
    const bytes = picturesIn(this.came, path)
    if (bytes === undefined) return undefined
    const found = [...this.#same.values()].find((target) => {
      const old = picturesIn(this.#gave, target)
      return old !== undefined && Math.abs(old.length - bytes.length) <= trailing && startsAlike(old, bytes)
    })
    if (found !== undefined) this.#same.set(this.#marks.of(path), found)
    return found
  }
  readonly markIn = (deck: DeckReader, path: string): string => new PartMarks(deck).of(path)
  readonly resembling = (tree: Element, like: Element | undefined): Element => {
    const known = new Map<string, string[]>()
    for (const path of like === undefined ? [] : ownedBy(like)) {
      const mark = this.#gaveMarks.of(path)
      known.set(mark, [...(known.get(mark) ?? []), path])
    }
    return known.size === 0
      ? tree
      : changeReferences(tree, (value) => {
          const r = readReference(value),
            alikes =
              r === undefined || r.external
                ? undefined
                : known.get(
                    isArriving(r.target) ? this.#marks.of(arrivingPath(r.target)) : this.#gaveMarks.of(r.target),
                  ),
            here = alikes !== undefined && alikes.length > 1 ? alikes.shift() : alikes?.[0]
          return r === undefined || here === undefined ? value : referenceTo(r.type, here)
        })
  }
  readonly treeOf = (target: string): Element | undefined =>
    isArriving(target) ? this.came.tree(arrivingPath(target)) : this.#gave.tree(target)
  readonly bring = (tree: Element, hasOwnCopies = false): Brought => {
    const renamed = new Map<string, string>(),
      changes: DeckChange[] = []
    for (const target of ownedBy(tree))
      if (isArriving(target) || (this.#mine.part(target) === undefined && this.#gave.part(target) !== undefined)) {
        const brought = isArriving(target)
          ? this.#bringOne(this.came, arrivingPath(target))
          : this.#bringOne(this.#gave, target)
        renamed.set(target, brought.path)
        changes.push(...brought.changes)
      }
    const copies = hasOwnCopies
      ? carryParts(
          this.#mine,
          this.#mine,
          ownedBy(tree).filter((target) => !renamed.has(target)),
          this.#ids,
        )
      : undefined
    for (const [from, to] of copies?.renamed ?? []) renamed.set(from, to)
    changes.push(...(copies?.changes ?? []))
    return { tree: renamed.size === 0 ? tree : withRenamedTargets(tree, renamed), changes }
  }
  #bringOne(from: DeckReader, path: string): { readonly path: string; readonly changes: readonly DeckChange[] } {
    const part = from.part(path),
      key = `${from === this.came ? 'came' : 'gave'} ${path}`,
      known = this.#brought.get(key)
    if (known !== undefined) return known
    if (part === undefined) return { path, changes: [] }
    const made =
      media.test(part.type) && part.content.kind === 'bytes'
        ? this.#picture(path, part.type, part.content.bytes)
        : undefined
    if (made !== undefined) {
      this.#brought.set(key, made)
      return made
    }
    const carried = carryParts(from, this.#mine, [path], this.#ids)
    return { path: carried.renamed.get(path) ?? path, changes: carried.changes }
  }
  #picture(
    path: string,
    type: string,
    bytes: Uint8Array,
  ): { readonly path: string; readonly changes: readonly DeckChange[] } {
    const ending = path.includes('.') ? path.slice(path.lastIndexOf('.') + 1) : 'bin',
      name = `ppt/media/${contentMark(bytes)}.${ending}`
    return {
      path: name,
      changes:
        this.#mine.part(name) === undefined
          ? [addingPart(Schema.decodeUnknownSync(UserText)(name), bytesPart(type, bytes))]
          : [],
    }
  }
}
