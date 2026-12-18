import { Shelf } from './resource.ts'
import type { ReplyOf } from './calls.ts'
import { outcomeOf, type Outcome } from './library.ts'
import { clashPlaces, reviewed, type Clash, type ReviewPlace, type Shown } from './review-places.ts'
import type { Wire } from './wire.ts'

type Fetched = ReplyOf<'fetch'>
export type PastChange = NonNullable<Fetched['changes']>[number]
export type Difference = NonNullable<Fetched['differences']>[number]
export type Part = NonNullable<Fetched['outline']>[number]
type CellShown = NonNullable<Fetched['cells']>[number][number]
export interface Content { readonly text: readonly { readonly place: string; readonly text: string; readonly kind?: string | undefined }[]; readonly rows: readonly { readonly key: string; readonly cells: readonly { readonly key: string; readonly shown: CellShown }[] }[]; readonly more: boolean }
export interface Comparison { readonly differences: readonly Difference[]; readonly more: boolean }
export interface Draft { readonly id: string; readonly title: string | undefined; readonly revision: number; readonly places: readonly ReviewPlace[] }
export interface Approval { readonly state: string; readonly title: string | undefined }
export interface DownloadReady { readonly url: string | undefined; readonly approval: string | undefined; readonly copy: string; readonly notCurrent: ReplyOf<'download'>['notCurrent'] }
export type DownloadFormat = 'office' | 'pdf' | 'png' | 'csv' | 'original'
export interface Merged { readonly status: string; readonly reviewUrl: string | undefined }

const pages = 5
const together = 6
const mostPlaces = 200

export class Papers {
  readonly #wire: Wire
  readonly history: Shelf<readonly PastChange[]>
  readonly draft: Shelf<Draft>
  readonly comparison: Shelf<Comparison>
  readonly outline: Shelf<readonly Part[]>
  readonly content: Shelf<Content>
  constructor(wire: Wire) {
    this.#wire = wire
    this.outline = new Shelf<readonly Part[]>(async (key) => { const [id = ''] = key.split(' '); return (await wire.calls.act('fetch', { id, what: 'outline', limit: 500 })).outline ?? [] })
    this.content = new Shelf((key) => { const [id = '', , ...place] = key.split(' '); return this.#content(id, place.join(' ')) })
    this.history = new Shelf((id) => this.#history(id))
    this.draft = new Shelf((key) => { const [file = '', draft = ''] = key.split(' '); return this.#draft(file, draft) })
    this.comparison = new Shelf((key) => { const [file = '', from = '0', to] = key.split(' '); return this.#compare(file, Number(from), to === undefined ? undefined : Number(to)) })
  }
  readonly restore = async (id: string, revision: number, baseRevision: number): Promise<Outcome> => outcomeOf((await this.#wire.calls.act('restore', { id, revision, baseRevision })).approvalUrl)
  readonly undo = async (of: readonly string[]): Promise<Outcome & { readonly toReview: boolean }> => {
    const reply = await this.#wire.calls.act('undo', { of: [...of] })
    return { ...outcomeOf(reply.approvalUrl), toReview: reply.status === 'to_review' }
  }
  readonly download = async (id: string, format: DownloadFormat, more: { readonly numbersOnly?: boolean; readonly revision?: number; readonly place?: string }): Promise<DownloadReady> => {
    const reply = await this.#wire.calls.act('download', { id, format, ...more })
    return { url: reply.url, ...outcomeOf(reply.approvalUrl), copy: reply.copy, notCurrent: reply.notCurrent }
  }
  readonly decide = async (id: string, item: string, choice: string): Promise<string> => (await this.#wire.calls.act('decide', { id, item, choice })).status
  readonly merge = async (id: string, draft: string, baseRevision: number, close: boolean): Promise<Merged> => {
    const reply = await this.#wire.calls.act('merge', { id, draft, baseRevision, close })
    return { status: reply.status, reviewUrl: reply.reviewUrl }
  }

  async #content(id: string, place: string): Promise<Content> {
    const reply = await this.#wire.calls.act('fetch', { id, what: 'content', place, limit: 200 })
    return { text: reply.text ?? [], rows: (reply.cells ?? []).map((row, down) => ({ key: `row ${down}`, cells: row.map((shown, across) => ({ key: `column ${across}`, shown })) })), more: reply.next !== undefined }
  }
  async #history(id: string): Promise<readonly PastChange[]> {
    let changes: readonly PastChange[] = [], after: string | undefined
    for (let page = 0; page < pages; page++) {
      const reply = await this.#wire.calls.act('fetch', { id, what: 'history', limit: 100, ...(after === undefined ? {} : { after }) })
      changes = [...changes, ...reply.changes ?? []]
      after = reply.next
      if (after === undefined) break
    }
    return [...changes].sort((a, b) => b.revision - a.revision)
  }
  async #compare(id: string, since: number, revision: number | undefined, draft?: string): Promise<Comparison> {
    const reply = await this.#wire.calls.act('fetch', { id, what: 'comparison', since, limit: 500, ...(revision === undefined ? {} : { revision }), ...(draft === undefined ? {} : { draft }) })
    return { differences: reply.differences ?? [], more: reply.next !== undefined }
  }
  async #draft(file: string, draft: string): Promise<Draft> {
    const [reply, about] = await Promise.all([this.#wire.calls.act('fetch', { id: file, what: 'draft', draft, limit: 500 }), this.#wire.calls.act('fetch', { id: file, what: 'outline', limit: 1 })])
    const clashes = reply.clashes ?? []
    return { id: draft, title: about.title, revision: reply.revision, places: clashPlaces(clashes).length === 0 ? reviewed(clashes, [], new Map()) : await this.#sides(file, draft, clashes) }
  }
  async #sides(file: string, draft: string, clashes: readonly Clash[]): Promise<readonly ReviewPlace[]> {
    const { differences } = await this.#compare(file, 0, undefined, draft), changed = new Set(differences.map((d) => d.place)), wanted = clashPlaces(clashes).filter((place) => changed.has(place)).slice(0, mostPlaces)
    let now: readonly (readonly [string, Shown])[] = []
    for (let at = 0; at < wanted.length; at += together) now = [...now, ...await Promise.all(wanted.slice(at, at + together).map(async (place) => [place, await this.#shownAt(file, place)] as const))]
    return reviewed(clashes, differences, new Map(now))
  }
  async #shownAt(id: string, place: string): Promise<Shown> {
    const { cells, text } = await this.#wire.calls.act('fetch', { id, what: 'content', place, limit: 1 })
    return { cell: cells?.[0]?.[0], text: text?.[0]?.text }
  }
}
