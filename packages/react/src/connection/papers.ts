import { savedVersions } from './saved-versions.ts'
import type { DelimitedOutput, SlideOutput } from '@office/core'
import type { Scope, Shelf } from './resource.ts'
import type { ReplyOf } from './calls.ts'
import { outcomeOf, type Outcome } from './library.ts'
import { Failure, report } from './failure.ts'
import {
  clashPlaces,
  heldPlace,
  reviewed,
  type Clash,
  type HeldPlace,
  type ReviewPlace,
  type Shown,
  type SidesNow,
} from './review-places.ts'
import type { LockedCopy, Wire } from './wire.ts'

type Fetched = ReplyOf<'fetch'>
export type PastChange = NonNullable<Fetched['changes']>[number]
export type Difference = NonNullable<Fetched['differences']>[number]
export type Part = NonNullable<Fetched['outline']>[number]
type CellShown = NonNullable<Fetched['cells']>[number][number]
export interface Content {
  readonly text: readonly { readonly place: string; readonly text: string; readonly kind?: string | undefined }[]
  readonly rows: readonly {
    readonly key: string
    readonly cells: readonly { readonly key: string; readonly shown: CellShown }[]
  }[]
  readonly more: boolean
}
export interface Comparison {
  readonly total?: number
  readonly differences: readonly Difference[]
  readonly more: boolean
}
interface Sides {
  readonly of: string
  readonly differences: readonly Difference[]
  readonly now: ReadonlyMap<string, SidesNow>
}
export interface Draft {
  readonly review?: string | undefined
  readonly id: string
  readonly title: string | undefined
  readonly revision: number
  readonly fileRevision: number
  readonly places: readonly ReviewPlace[]
  readonly state: Fetched['draftState']
  readonly mayDecide: boolean
  readonly handedOver: Fetched['handedOver']
  readonly alsoIn: NonNullable<Fetched['alsoIn']>
  readonly notes: readonly string[]
  readonly sides: Sides | undefined
}
export interface HeldPlaces {
  readonly places: readonly HeldPlace[]
  readonly next: string | undefined
}
export interface Approval {
  readonly state: string
  readonly title: string | undefined
}
type Outdated = NonNullable<ReplyOf<'download'>['notCurrent']>[number]
export interface DownloadReady {
  readonly url: string | undefined
  readonly list: string | undefined
  readonly approval: string | undefined
  readonly copy: string | undefined
  readonly revision: number
  readonly notCurrent: readonly Outdated[]
  readonly next?: string | undefined
  readonly warningCount?: number
  readonly confirmableCount?: number
  readonly notCheckable: number
  readonly more: boolean
  readonly notExact: readonly string[]
  readonly notes: readonly string[]
}
export type DocumentCopy = 'doc' | 'odt' | 'rtf' | 'html'
export type DownloadFormat =
  'office' | 'pdf' | 'png' | 'csv' | 'tsv' | 'ods' | 'xls' | 'xlsb' | DocumentCopy | 'original'
interface DownloadOptions {
  readonly numbersOnly?: boolean
  readonly toRefresh?: boolean
  readonly revision?: number
  readonly place?: string
}
interface ExportOptions extends DownloadOptions {
  readonly delimited?: DelimitedOutput
  readonly slides?: SlideOutput
  readonly encoding?: 'jpeg' | 'png'
  readonly width?: number
  readonly after?: string
}
export interface Merged extends Outcome {
  readonly status: string
  readonly notes: readonly string[]
}

const pages = 5
const together = 6
const mostPlaces = 200
const heldAtOnce = 200
const oldNumbersAtOnce = 500

const wordsOf = ({ shown, error, value, lastKnown }: CellShown): string =>
  String(shown ?? error ?? value ?? lastKnown ?? 'empty')
export class Papers {
  readonly #wire: Wire
  readonly #saved: ReturnType<typeof savedVersions>
  readonly history: Shelf<readonly PastChange[]>
  readonly draft: Shelf<Draft>
  readonly comparison: Shelf<Comparison>
  readonly inDraft: Shelf<Comparison>
  readonly held: Shelf<HeldPlaces>
  readonly outline: Shelf<readonly Part[]>
  readonly content: Shelf<Content>
  constructor(wire: Wire, scope: Scope) {
    this.#wire = wire
    this.outline = scope.shelf<readonly Part[]>(async (key) => {
      const [id = ''] = key.split(' ')
      return (await wire.calls.act('fetch', { id, what: 'outline', limit: 500 })).outline ?? []
    })
    this.content = scope.shelf((key) => {
      const [id = '', , ...place] = key.split(' ')
      return this.#content(id, place.join(' '))
    })
    this.#saved = savedVersions(wire, scope)
    this.history = scope.shelf((id) => this.#history(id))
    this.draft = scope.shelf((key) => {
      const [file = '', draft = ''] = key.split(' ')
      return this.#draft(file, draft)
    }, true)
    this.held = scope.shelf((key) => {
      const [file = '', draft = '', , , item = '', after = '0'] = key.split(' ')
      return this.#held(file, draft, item, after)
    })
    this.inDraft = scope.shelf((key, soon) => {
      const [file = '', draft = '', revision] = key.split(' ')
      return this.#compare(file, 0, Number(revision), draft, soon)
    })
    this.comparison = scope.shelf((key, soon) => {
      const [file = '', from, to] = key.split(' ')
      return this.#compare(file, Number(from), Number(to), undefined, soon)
    })
  }
  static savedOf(papers: Papers): ReturnType<typeof savedVersions> {
    return papers.#saved
  }
  readonly forget = (file: string): void => {
    for (const shelf of [
      this.outline,
      this.content,
      this.history,
      ...Object.values(this.#saved),
      this.draft,
      this.comparison,
      this.inDraft,
      this.held,
    ])
      shelf.clear((key) => key.split(' ')[0] === file)
  }
  readonly restore = async (id: string, revision: number, baseRevision: number): Promise<Outcome> =>
    outcomeOf((await this.#wire.calls.act('restore', { id, revision, baseRevision })).approvalUrl)
  readonly undo = async (of: readonly string[]): Promise<Outcome & { readonly review: string | undefined }> => {
    const reply = await this.#wire.calls.act('undo', { of: [...of] })
    return { ...outcomeOf(reply.approvalUrl), review: reply.reviewUrl }
  }
  readonly #export = async (id: string, format: DownloadFormat, more: ExportOptions): Promise<DownloadReady> => {
    const { encoding, ...options } = more
    const reply = await this.#wire.calls.act('download', {
      id,
      limit: oldNumbersAtOnce,
      ...options,
      format: encoding ?? format,
    })
    return {
      url: reply.url,
      list: reply.listUrl,
      ...outcomeOf(reply.approvalUrl),
      copy: reply.copy,
      revision: reply.revision ?? 0,
      notCurrent: reply.notCurrent ?? [],
      next: reply.next,
      warningCount: reply.warningCount ?? reply.notCurrent?.length ?? 0,
      confirmableCount: reply.confirmableCount ?? 0,
      notCheckable: reply.notCheckable ?? 0,
      more: reply.next !== undefined,
      notExact: reply.notExact ?? [],
      notes: reply.notes ?? [],
    }
  }
  readonly lockedCopy = (url: string, password: string): Promise<LockedCopy> => this.#wire.lockedCopy(url, password)
  readonly download: (
    id: string,
    format: 'office' | 'pdf' | 'png' | 'csv' | 'original',
    more: DownloadOptions,
  ) => Promise<DownloadReady> = this.#export
  static exportOf(papers: Papers) {
    return papers.#export
  }
  readonly stillHold = async (id: string, baseRevision: number, inputs: readonly Outdated[] = []): Promise<Outcome> => {
    const reviewed = inputs
      .filter((n) => n.confirmable === true)
      .map(({ place, lastKnown }) => ({ place, value: lastKnown }))
    const { request, seen } = await this.#wire.calls.act('fetch', { id, what: 'outline', limit: 1 })
    return outcomeOf(
      (
        await this.#wire.calls.act('edit', {
          id,
          request,
          seen: [seen],
          baseRevision,
          edits: [{ edit: 'confirmResults', oldIsFine: true, reviewed }],
        })
      ).approvalUrl,
    )
  }
  readonly decide = async (
    id: string,
    decisions: readonly { readonly item: string; readonly choice: string }[],
  ): Promise<{ readonly change: string | undefined }> => {
    const { change } = await this.#wire.calls.act('decide', { id, decisions: [...decisions] })
    return { change }
  }
  readonly letAgentDecide = async (draft: string, isOn: boolean): Promise<void> => {
    await this.decide(draft, [{ item: draft, choice: isOn ? 'agent' : 'person' }])
  }
  readonly followAgent = (): Promise<void> =>
    this.draft.refresh((key) => {
      const now = this.draft.of(key).view()
      return now.state === 'ready' && now.value.handedOver !== undefined
    })
  readonly merge = async (
    id: string,
    draft: string,
    baseRevision: number,
    close: boolean,
    review?: string,
  ): Promise<Merged> => {
    const reply = await this.#wire.calls.act('merge', {
      id,
      draft,
      baseRevision,
      close,
      ...(review === undefined ? {} : { review }),
    })
    return { ...outcomeOf(reply.approvalUrl), status: reply.status, notes: reply.notes ?? [] }
  }

  async #content(id: string, place: string): Promise<Content> {
    const reply = await this.#wire.calls.act('fetch', { id, what: 'content', place, limit: 200 })
    return {
      text: reply.text ?? [],
      rows: (reply.cells ?? []).map((row, down) => ({
        key: `row ${down}`,
        cells: row.map((shown, across) => ({ key: `column ${across}`, shown })),
      })),
      more: reply.next !== undefined,
    }
  }
  async #history(id: string): Promise<readonly PastChange[]> {
    let changes: readonly PastChange[] = [],
      after: string | undefined
    for (let page = 0; page < pages; page++) {
      const reply = await this.#wire.calls.act('fetch', {
        id,
        what: 'history',
        limit: 100,
        ...(after === undefined ? {} : { after }),
      })
      changes = [...changes, ...(reply.changes ?? [])]
      after = reply.next
      if (after === undefined) break
    }
    return [...changes].sort((a, b) => b.revision - a.revision)
  }
  async #compare(
    id: string,
    since: number,
    revision: number,
    draft?: string,
    soon?: (page: Comparison) => void,
  ): Promise<Comparison> {
    const differences: Difference[] = []
    let after: string | undefined
    for (;;) {
      const reply = await this.#wire.calls.act('fetch', {
        id,
        what: 'comparison',
        since,
        revision,
        limit: 500,
        ...(after === undefined ? {} : { after }),
        ...(draft === undefined ? {} : { draft }),
      })
      if (reply.revision !== revision || (after !== undefined && after === reply.next))
        throw new Failure('changed_since', 'The comparison changed. Open it again')
      differences.push(...(reply.differences ?? []))
      after = reply.next
      if (after === undefined) return { differences, more: false, total: differences.length }
      soon?.({
        differences: [...differences],
        more: true,
        ...(reply.differenceCount === undefined ? {} : { total: reply.differenceCount }),
      })
    }
  }
  async #draft(file: string, draft: string): Promise<Draft> {
    const reply = await this.#wire.calls.act('fetch', { id: file, what: 'draft', draft, limit: 500 }),
      { clashes = [] } = reply,
      sides =
        clashPlaces(clashes).length === 0
          ? undefined
          : await this.#sides(file, draft, clashes, reply.fileRevision ?? reply.revision, reply.revision)
    return {
      id: draft,
      review: reply.review,
      title: reply.title,
      revision: reply.revision,
      fileRevision: reply.fileRevision ?? reply.revision,
      state: reply.draftState,
      mayDecide: reply.youMay === 'decide',
      handedOver: reply.handedOver,
      alsoIn: reply.alsoIn ?? [],
      notes: reply.notes ?? [],
      sides,
      places: sides === undefined ? reviewed(clashes, [], new Map()) : reviewed(clashes, sides.differences, sides.now),
    }
  }
  async #held(id: string, draft: string, place: string, after: string): Promise<HeldPlaces> {
    const { clashes = [], next } = await this.#wire.calls.act('fetch', {
      id,
      what: 'draft',
      draft,
      place,
      after,
      limit: heldAtOnce,
    })
    return { places: clashes.map(heldPlace), next }
  }
  async #sides(file: string, draft: string, clashes: readonly Clash[], main: number, revision: number): Promise<Sides> {
    const of = [main, revision, ...clashes.map(({ item }) => item)].join(' '),
      before = this.draft.of(`${file} ${draft}`).view()
    if (before.state === 'ready' && before.value.sides?.of === of) return before.value.sides
    const { differences } = await this.#compare(file, 0, revision, draft),
      changed = new Set(differences.map((d) => d.place)),
      wanted = clashPlaces(clashes).slice(0, mostPlaces)
    let now: readonly (readonly [string, SidesNow])[] = []
    for (let at = 0; at < wanted.length; at += together)
      now = [
        ...now,
        ...(await Promise.all(
          wanted.slice(at, at + together).map(
            async (place) =>
              [
                place,
                {
                  main: await this.#shownAt(file, place),
                  draft: changed.has(place) ? undefined : await this.#shownAt(file, place, draft),
                },
              ] as const,
          ),
        )),
      ]
    return { of, differences, now: new Map(now) }
  }
  async #shownAt(id: string, place: string, draft?: string): Promise<Shown | undefined> {
    try {
      const { cells = [], text } = await this.#wire.calls.act('fetch', {
          id,
          what: 'content',
          place,
          limit: 6,
          ...(draft === undefined ? {} : { draft }),
        }),
        [row = []] = cells,
        [only] = row
      return cells.length === 1 && row.length === 1
        ? { cell: only, text: undefined }
        : {
            cell: undefined,
            text: cells.length === 0 ? text?.[0]?.text : cells.map((all) => all.map(wordsOf).join(', ')).join(' / '),
          }
    } catch (error) {
      return report(error, ({ reason, message }) => {
        if (reason === 'offline') throw new Failure(reason, message)
        return undefined
      })
    }
  }
}
