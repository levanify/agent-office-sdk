import { Schema } from 'effect'
import { UserText, type Context } from '@office/core'
import { LinkId, SourceId, type Link } from '@office/draw'
import { bytesOfText, everyElement, type Element } from '@office/ooxml'
import type { DeckChange } from '../model/changes.ts'
import { contentMark } from '../model/encoding.ts'
import type { DeckReader } from '../model/deck.ts'
import { newName } from '../model/targets.ts'
import { markOfRun } from './matched-letters.ts'
import type { Marks } from './merged-paragraph.ts'
const readSourceId = Schema.decodeUnknownSync(SourceId)

export const marksOf = (tree: Element): readonly string[] =>
  [...everyElement(tree)].flatMap((e) => {
    const mark = markOfRun(e)
    return mark === undefined ? [] : [mark]
  })
const shapeOf = (at: string): string => at.split('/').slice(0, 2).join('/'),
  markAt = (at: string): string | undefined => at.split('/').find((p) => p.startsWith('t_'))

export class FollowingMarks {
  readonly #mine: DeckReader
  readonly #ids: Pick<Context, 'ids'>
  readonly #inCame: ReadonlySet<string>
  readonly #staying: ReadonlySet<string>
  readonly #moved = new Set<string>()
  readonly typed = new Set<string>()
  #waiting: readonly { readonly at: string; readonly change: DeckChange }[] = []
  constructor(mine: DeckReader, ids: Pick<Context, 'ids'>, inCame: ReadonlySet<string>, staying: ReadonlySet<string>) {
    this.#mine = mine
    this.#ids = ids
    this.#inCame = inCame
    this.#staying = staying
  }
  readonly at = (place: string): Marks => ({
    isInCame: (mark) => this.#inCame.has(mark),
    arrives: (mark) => this.#arrives(place, mark),
    typedOver: (mark) => {
      const link = this.#linksOf(mark).find((l) => l.at === `${place}/${mark}`)
      if (link === undefined || this.typed.has(link.at)) return
      this.typed.add(link.at)
      this.#waiting = [...this.#waiting, { at: link.at, change: { kind: 'link', id: link.id } }]
    },
  })
  readonly taken = (isHere: (at: string) => boolean = () => true): readonly DeckChange[] => {
    const now = this.#waiting.filter((w) => isHere(w.at))
    this.#waiting = this.#waiting.filter((w) => !isHere(w.at))
    return now.map((w) => w.change)
  }
  #linksOf(mark: string): readonly Link[] {
    return this.#mine.margin.links.filter((l) => l.kind === 'derived_from' && markAt(l.at) === mark)
  }
  #arrives(place: string, mark: string): string | undefined {
    const links = this.#linksOf(mark),
      free = links.find((l) => !this.#moved.has(l.id) && !this.#staying.has(`${shapeOf(l.at)}/${mark}`)),
      like = free ?? links[0]
    if (like === undefined) return undefined
    const next = free === undefined ? `t_${contentMark(bytesOfText(this.#ids.ids.next()))}` : mark,
      id = free === undefined ? Schema.decodeUnknownSync(LinkId)(`l_${newName(this.#ids)}`) : like.id
    this.#moved.add(id)
    const at = Schema.decodeUnknownSync(UserText)(`${place}/${next}`)
    this.#waiting = [...this.#waiting, { at, change: { kind: 'link', id, link: { ...like, id, at } } }]
    return next
  }
}
export function movedAlong(mine: DeckReader, from: string, to: string): readonly DeckChange[] {
  const next = (at: string): UserText | undefined =>
    at === from || at.startsWith(`${from}/`)
      ? Schema.decodeUnknownSync(UserText)(`${to}${at.slice(from.length)}`)
      : undefined
  return [
    ...mine.margin.links.flatMap((link): readonly DeckChange[] => {
      const at = next(link.at)
      return at === undefined ? [] : [{ kind: 'link', id: link.id, link: { ...link, at } }]
    }),
    ...mine.margin.sources.flatMap((source): readonly DeckChange[] => {
      const at = next(source.at)
      return at === undefined ? [] : [{ kind: 'source', id: readSourceId(source.id), source: { ...source, at } }]
    }),
  ]
}
