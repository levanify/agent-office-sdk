import { isRefusal, namesInShort, placeFrom, refuse, type Refusal, type RawEdit, type Role } from '@office/core'
import { readsTheSame } from '@office/draw'
import { checkOrder, type Sight } from './numbered-places.ts'
import { artifact } from '../store/artifact.ts'
import { look, type Look, type Marks } from '../store/look.ts'
import type { HeldFile } from './held.ts'
import { NeedMore, type Wanted, type Work } from './keeper.ts'
import { printOfContent } from '../store/together/transaction.ts'

interface Known extends Look {
  readonly behind: bigint
}
export interface Relied {
  readonly mark: string
  readonly revision: number
}
export interface Moved {
  readonly file: string
  readonly place: string
  readonly shownAt: string
  readonly since: number
}
export type ReliedOn = ReadonlyMap<string, ReadonlyMap<string, Relied>>
export interface Basis {
  readonly request: string
  readonly seen: readonly string[]
  readonly reliedOn: readonly string[] | undefined
}

const reachedFrom = (all: readonly Known[], from: readonly number[]): bigint =>
  all.reduce((mask, l) => (from.includes(l.number) ? mask | bit(l.number) | l.behind : mask), 0n)
const named = 4
const bit = (n: number): bigint => 1n << BigInt(n)
const numberIn = (token: string, request: string): number | undefined => {
  const [its, n, more] = token.split('.')
  return its === request && more === undefined && n !== undefined && /^\d{1,6}$/.test(n) ? Number(n) : undefined
}
export const tokenOf = (request: string, number: number): string => `${request}.${number}`
export const partsOfFile = (file: string): Wanted => {
  const [id = '', branch = 'main'] = file.split('#')
  return { artifact: id, branch, how: 'source' }
}
export const fileOf = (id: string, branch: string): string => (branch === 'main' ? id : `${id}#${branch}`)

const marksNow = (held: HeldFile): ((place: string) => string) => {
  const markOf = held.file.marks()
  return (place) => markOf(placeFrom(place)) ?? ''
}
async function whoMoved(work: Work, held: HeldFile, places: readonly Moved[], request: string): Promise<string> {
  const from = Math.min(...places.map((p) => p.since))
  await work.reach(held, from)
  const others = held
      .after(from)
      .filter(
        (c) =>
          (c.recorded.edits.length > 0 || c.recorded.results !== undefined) &&
          (c.requestId !== request || c.via === 'system' || c.via === 'merge'),
      ),
    uses = places.filter((p) => p.place !== '').map((p) => ({ uses: placeFrom(p.place), what: 'content' as const }))
  const direct = others.filter((c) => held.file.clashes(uses, c.recorded.touched)),
    by = direct.length > 0 ? direct : others
  if (by.length === 0) return ', through your own edits'
  return `: ${by
    .slice(-named)
    .map(
      (c) =>
        `${c.via === 'system' ? 'Agent Office' : c.byName} in version ${c.revision}${c.says === '' ? '' : ` (${c.says})`}`,
    )
    .join(', ')}${direct.length > 0 ? '' : ', by changing what it is worked out from'}`
}
export class Looks {
  readonly #known = new Map<string, readonly Known[]>()

  async #all(work: Work, request: string): Promise<readonly Known[]> {
    const name = `${work.asking.organisation}/${request}`,
      had = this.#known.get(name) ?? []
    const more = await work.tx.all(look.since, { request, after: had.at(-1)?.number ?? -1 })
    const behind = new Map(had.map((l) => [l.number, l.behind])),
      all = [...had]
    for (const next of more) {
      const its = next.after.reduce((sum, n) => sum | bit(n) | (behind.get(n) ?? 0n), 0n)
      behind.set(next.number, its)
      all.push({ ...next, behind: its })
    }
    this.#known.delete(name)
    this.#known.set(name, all)
    for (const oldest of this.#known.keys()) {
      if (this.#known.size <= 500) break
      this.#known.delete(oldest)
    }
    return all
  }
  forget(work: Work, request: string): void {
    this.#known.delete(`${work.asking.organisation}/${request}`)
  }

  numbers(request: string, seen: readonly string[]): readonly number[] | Refusal {
    const numbers = seen.map((token) => numberIn(token, request)).filter((n) => n !== undefined)
    return numbers.length === seen.length
      ? numbers
      : refuse(
          'other_request',
          `These "seen" belong to different tasks, not all to the request ${request}. Read what you work from again with only the last of them, and then send the "seen" of that reply alone`,
        )
  }
  async relied(work: Work, basis: Basis): Promise<ReliedOn | Refusal> {
    const all = await this.#all(work, basis.request),
      named = this.numbers(basis.request, basis.reliedOn ?? basis.seen)
    if (isRefusal(named)) return named
    const by = new Map(all.map((l) => [l.number, l]))
    if (named.some((n) => !by.has(n))) return refuse('other_request', 'We never gave out this "seen"')
    const reached = named.reduce((sum, n) => sum | bit(n) | (by.get(n)?.behind ?? 0n), 0n)
    const counted = basis.reliedOn === undefined ? all : all.filter((l) => named.includes(l.number))
    const found = new Map<string, Map<string, Relied>>(),
      newest = new Map<string, readonly { readonly look: Known; readonly isOwn: boolean }[]>(),
      twice: string[] = [],
      edited = new Set<string>()
    const isReached = (l: Known): boolean => (reached & bit(l.number)) !== 0n
    for (const l of [...counted].sort((a, b) => b.number - a.number))
      for (const part of l.marks) {
        const places = found.get(part.file) ?? new Map<string, Relied>(),
          own = new Set(part.own)
        found.set(part.file, places)
        for (const [place, mark] of Object.entries(part.marks)) {
          const name = `${part.file} ${place}`
          if (edited.has(name)) continue
          if (part.own !== undefined && isReached(l)) edited.add(name)
          const later = newest.get(name) ?? [],
            isOwn = own.has(place)
          if (
            later.some(
              (k) =>
                (k.look.behind & bit(l.number)) !== 0n &&
                (basis.reliedOn !== undefined || isReached(k.look) || !isReached(l) || k.isOwn),
            )
          )
            continue
          const had = places.get(place)
          if (had !== undefined && !readsTheSame(had.mark, mark)) {
            if (!isOwn) twice.push(`${this.#shownAt(work, part.file, place)} in ${part.file}`)
            continue
          }
          newest.set(name, [...later, { look: l, isOwn }])
          if (had === undefined) places.set(place, { mark, revision: part.revision })
        }
      }
    return twice.length === 0
      ? found
      : refuse(
          'changed_since',
          `You have seen ${namesInShort([...new Set(twice)])} twice, and it was not the same. Read it again, and send the "seen" of that reply both as "seen" and as "reliedOn"`,
        )
  }
  async order(
    work: Work,
    basis: Basis,
    held: HeldFile,
    base: number,
    edits: readonly RawEdit[],
    role: Role,
  ): Promise<Refusal | (() => string[])> {
    const file = fileOf(held.key.artifact, held.key.branch)
    const numbers = this.numbers(basis.request, [...basis.seen, ...(basis.reliedOn ?? [])])
    if (isRefusal(numbers)) return numbers
    const all = await this.#all(work, basis.request)
    const reached = reachedFrom(all, numbers),
      named = basis.reliedOn === undefined ? numbers : this.numbers(basis.request, basis.reliedOn)
    if (isRefusal(named)) return named
    const relied = reachedFrom(all, named)
    const reads: Sight[] = []
    for (const l of all) {
      if ((reached & bit(l.number)) === 0n) continue
      for (const part of l.marks)
        if (part.file === file && (part.revision <= base || (relied & bit(l.number)) !== 0n)) {
          reads.push({
            number: l.number,
            behind: l.behind,
            revision: part.revision,
            marks: Object.keys(part.marks),
            own: part.own !== undefined,
          })
        }
    }
    if (!reads.some((r) => r.marks.length > 0)) return () => []
    const since = reads.reduce((n, r) => Math.min(n, Math.max(0, r.revision - (r.own ? 1 : 0))), base)
    if (held.revision - since > 5_000)
      return refuse('changed_since', 'Read the current order again in a new request before editing.')
    await work.reach(held, since)
    const { type, placeOf, shownAt } = held.file
    return checkOrder(
      {
        type,
        placeOf,
        shownAt,
        clashes: held.file.clashes,
        asOf: (at, read) => held.asOf(at, read),
        nameOf: (key) => {
          if (type !== 'deck') return key
          const part = held.file.read({ what: 'outline', place: key, limit: 1, after: undefined, role })
          const title = isRefusal(part) ? undefined : part.outline?.[0]?.title.split(' (layout ')[0]
          return title !== undefined && title !== '' ? title + ' (' + key + ')' : key
        },
      },
      reads,
      base,
      edits,
    )
  }
  async seenEdits(work: Work, basis: Basis, held: HeldFile): Promise<ReadonlySet<number>> {
    const named = this.numbers(basis.request, basis.seen)
    if (isRefusal(named)) return new Set()
    const all = await this.#all(work, basis.request),
      reached = reachedFrom(all, named),
      file = fileOf(held.key.artifact, held.key.branch),
      revisions = new Set<number>()
    for (const look of all) {
      if ((reached & bit(look.number)) === 0n) continue
      for (const part of look.marks) if (part.file === file && part.own !== undefined) revisions.add(part.revision)
    }
    return revisions
  }
  async renamedSince(work: Work, basis: Basis, id: string): Promise<Refusal | undefined> {
    const all = await this.#all(work, basis.request),
      named = this.numbers(basis.request, basis.reliedOn ?? basis.seen),
      about = await work.about(id)
    if (isRefusal(named) || isRefusal(about)) return isRefusal(named) ? named : undefined
    const reached = all.filter((l) =>
        named.some((n) => n === l.number || ((all.find((k) => k.number === n)?.behind ?? 0n) & bit(l.number)) !== 0n),
      ),
      seen = reached
        .toReversed()
        .flatMap((l) => l.marks)
        .find((part) => part.file === id)?.named
    return seen === undefined || seen === printOfContent(about.row.title)
      ? undefined
      : refuse('changed_since', `It is called "${about.row.title}" since you read it. Read it again`)
  }
  #shownAt(work: Work, file: string, place: string): string {
    const { artifact: id, branch } = partsOfFile(file)
    return work.opened(id, branch)?.held.file.shownAt(placeFrom(place)) ?? 'something'
  }
  fitting(held: HeldFile, places: ReadonlyMap<string, Relied> | undefined): ReadonlyMap<string, string> {
    const markNow = marksNow(held)
    return new Map(
      [...(places ?? [])]
        .filter(([place, r]) => r.revision === held.revision || readsTheSame(r.mark, markNow(place)))
        .map(([place, r]) => [place, r.mark]),
    )
  }
  async stillFits(work: Work, relied: ReliedOn, request: string): Promise<Refusal | undefined> {
    const moved = await this.changed(work, relied),
      said: string[] = []
    for (const [file, places] of Map.groupBy(moved, (m) => m.file)) {
      const { artifact: id, branch } = partsOfFile(file),
        about = await work.about(id),
        opened = work.opened(id, branch),
        names = [...new Set(places.map((p) => p.shownAt))]
      if (isRefusal(about) || about.role === undefined || opened === undefined) {
        said.push(`Something in ${file} has changed since you read it`)
        continue
      }
      said.push(
        `${namesInShort(names)} in "${about.row.title}" (${file}) ${names.length === 1 ? 'has' : 'have'} changed since you read ${names.length === 1 ? 'it' : 'them'}${await whoMoved(work, opened.held, places, request)}`,
      )
    }
    return said.length === 0
      ? undefined
      : refuse(
          'changed_since',
          `${said.join('. ')}. Read again what changed, or name in "reliedOn" only the replies that this edit depends on`,
        )
  }
  async changed(work: Work, relied: ReliedOn): Promise<readonly Moved[]> {
    const ids = [...new Set([...relied.keys()].map((f) => partsOfFile(f).artifact))]
    const now = new Map((await work.tx.all(artifact.revisions, { ids })).map((r) => [r.id, r]))
    const moved: Moved[] = [],
      missing: Wanted[] = []
    for (const [file, places] of relied) {
      const { artifact: id, branch } = partsOfFile(file),
        row = now.get(id),
        opened = work.opened(id, branch)
      if (row === undefined || row.gone) {
        moved.push({ file, place: '', since: 0, shownAt: 'Something' })
        continue
      }
      const changedPlaces = [...places].filter(([, r]) => branch !== 'main' || r.revision !== row.revision)
      if (changedPlaces.length === 0) continue
      if (opened === undefined && work.asked(id, branch)) {
        moved.push({ file, place: '', since: 0, shownAt: 'Something' })
        continue
      }
      if (opened === undefined) {
        missing.push({ artifact: id, branch, how: 'source' })
        continue
      }
      const markNow = marksNow(opened.held)
      for (const [text, r] of changedPlaces) {
        const place = placeFrom(text)
        if (opened.held.revision !== r.revision && !readsTheSame(r.mark, markNow(text)))
          moved.push({
            file,
            place: text,
            since: r.revision,
            shownAt: opened.held.file.shownAt(place) ?? 'Something that was deleted',
          })
      }
    }
    if (missing.length > 0) throw new NeedMore(missing)
    return moved
  }
  async keep(work: Work, request: string, number: number, after: readonly number[], marks: Marks): Promise<void> {
    const named: Marks[number][] = []
    for (const part of marks) {
      const about =
        part.named === undefined && partsOfFile(part.file).branch === 'main' ? await work.about(part.file) : undefined
      named.push(about === undefined || isRefusal(about) ? part : { ...part, named: printOfContent(about.row.title) })
    }
    await work.tx.tell(look.add, { request, number, after, marks: JSON.stringify(named) })
  }
}
