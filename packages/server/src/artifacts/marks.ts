import { isRefusal, placeFrom, refuse, type Refusal } from '@office/core'
import { artifact } from '../store/artifact.ts'
import { look, type Look, type Marks } from '../store/look.ts'
import { NeedMore, type Wanted, type Work } from './keeper.ts'

interface Known extends Look { readonly behind: bigint }
export interface Relied { readonly mark: string; readonly revision: number }
export interface Moved { readonly file: string; readonly place: string; readonly shownAt: string }
export type ReliedOn = ReadonlyMap<string, ReadonlyMap<string, Relied>>
export interface Basis { readonly request: string; readonly seen: readonly string[]; readonly reliedOn: readonly string[] | undefined }

const bit = (n: number): bigint => 1n << BigInt(n)
const numberIn = (token: string, request: string): number | undefined => {
  const [its, n, more] = token.split('.')
  return its === request && more === undefined && n !== undefined && /^\d{1,6}$/.test(n) ? Number(n) : undefined
}
export const tokenOf = (request: string, number: number): string => `${request}.${number}`
export const partsOfFile = (file: string): Wanted => { const [id = '', branch = 'main'] = file.split('#'); return { artifact: id, branch, how: 'source' } }
export const fileOf = (id: string, branch: string): string => (branch === 'main' ? id : `${id}#${branch}`)

export class Looks {
  readonly #known = new Map<string, readonly Known[]>()

  async #all(work: Work, request: string): Promise<readonly Known[]> {
    const name = `${work.asking.organisation}/${request}`, had = this.#known.get(name) ?? []
    const more = await work.tx.all(look.since, { request, after: had.at(-1)?.number ?? -1 })
    const behind = new Map(had.map((l) => [l.number, l.behind])), all = [...had]
    for (const next of more) {
      const its = next.after.reduce((sum, n) => sum | bit(n) | (behind.get(n) ?? 0n), 0n)
      behind.set(next.number, its)
      all.push({ ...next, behind: its })
    }
    this.#known.delete(name)
    this.#known.set(name, all)
    for (const oldest of this.#known.keys()) { if (this.#known.size <= 500) break; this.#known.delete(oldest) }
    return all
  }
  forget(work: Work, request: string): void { this.#known.delete(`${work.asking.organisation}/${request}`) }

  numbers(request: string, seen: readonly string[]): readonly number[] | Refusal {
    const numbers = seen.map((token) => numberIn(token, request)).filter((n) => n !== undefined)
    return numbers.length === seen.length ? numbers : refuse('invalid', `"seen" has to come from a reply of the request ${request}`)
  }
  async relied(work: Work, basis: Basis): Promise<ReliedOn | Refusal> {
    const all = await this.#all(work, basis.request), named = this.numbers(basis.request, basis.reliedOn ?? basis.seen)
    if (isRefusal(named)) return named
    const by = new Map(all.map((l) => [l.number, l]))
    if (named.some((n) => !by.has(n))) return refuse('invalid', 'We never gave out this "seen"')
    const reached = named.reduce((sum, n) => sum | bit(n) | (by.get(n)?.behind ?? 0n), 0n)
    const counted = basis.reliedOn === undefined ? all : all.filter((l) => named.includes(l.number))
    const found = new Map<string, Map<string, Relied>>(), newest = new Map<string, readonly Known[]>()
    const isReached = (l: Known): boolean => (reached & bit(l.number)) !== 0n
    for (const l of [...counted].sort((a, b) => b.number - a.number)) for (const part of l.marks) {
      const places = found.get(part.file) ?? new Map<string, Relied>()
      found.set(part.file, places)
      for (const [place, mark] of Object.entries(part.marks)) {
        const name = `${part.file} ${place}`, later = newest.get(name) ?? []
        if (later.some((k) => (k.behind & bit(l.number)) !== 0n && (basis.reliedOn !== undefined || isReached(k) || !isReached(l)))) continue
        const had = places.get(place)
        if (had !== undefined && had.mark !== mark) return refuse('changed_since', `You have seen ${place} in ${part.file} twice, and it was not the same. Read it again, or name the reply you mean in "reliedOn"`)
        newest.set(name, [...later, l])
        if (had === undefined) places.set(place, { mark, revision: part.revision })
      }
    }
    return found
  }
  async stillFits(work: Work, relied: ReliedOn): Promise<Refusal | undefined> {
    const [first] = await this.changed(work, relied)
    if (first === undefined) return undefined
    const about = await work.about(partsOfFile(first.file).artifact), isOpen = !isRefusal(about) && about.role !== undefined
    return refuse('changed_since', `${isOpen ? first.shownAt : 'Something'} in ${first.file} has changed since you read it. Read it again, or name in "reliedOn" only the replies that this edit depends on`)
  }
  async changed(work: Work, relied: ReliedOn): Promise<readonly Moved[]> {
    const ids = [...new Set([...relied.keys()].map((f) => partsOfFile(f).artifact))]
    const now = new Map((await work.tx.all(artifact.revisions, { ids })).map((r) => [r.id, r]))
    const moved: Moved[] = [], missing: Wanted[] = []
    for (const [file, places] of relied) {
      const { artifact: id, branch } = partsOfFile(file), row = now.get(id), opened = work.opened(id, branch)
      if (row === undefined || row.gone) { moved.push({ file, place: '', shownAt: 'Something' }); continue }
      const changedPlaces = [...places].filter(([, r]) => branch !== 'main' || r.revision !== row.revision)
      if (changedPlaces.length === 0) continue
      if (opened === undefined && work.asked(id, branch)) { moved.push({ file, place: '', shownAt: 'Something' }); continue }
      if (opened === undefined) { missing.push({ artifact: id, branch, how: 'source' }); continue }
      for (const [text, r] of changedPlaces) {
        const place = placeFrom(text)
        if (opened.held.revision !== r.revision && opened.held.file.markOf(place) !== r.mark) moved.push({ file, place: text, shownAt: opened.held.file.shownAt(place) ?? 'Something that was deleted' })
      }
    }
    if (missing.length > 0) throw new NeedMore(missing)
    return moved
  }
  async keep(work: Work, request: string, number: number, after: readonly number[], marks: Marks): Promise<void> {
    await work.tx.tell(look.add, { request, number, after, marks: JSON.stringify(marks) })
  }
}
