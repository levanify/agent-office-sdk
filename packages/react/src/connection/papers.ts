import { Effect } from 'effect'
import { savedVersions } from './saved-versions.ts'
import type { DelimitedOutput, SlideOutput } from '@office/core'
import type { Scope, Shelf } from './resource.ts'
import type { ReplyOf } from './calls.ts'
import { outcomeOf, type Outcome } from './library.ts'
import { Failure } from './failure.ts'
import type { Work } from './page-runner.ts'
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
import type { Wire } from './wire.ts'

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
export interface DownloadOptions {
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
    this.outline = scope.shelf<readonly Part[]>((key) => {
      const [id = ''] = key.split(' ')
      return Effect.map(wire.calls.act('fetch', { id, what: 'outline', limit: 500 }), ({ outline = [] }) => outline)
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
  readonly restore = (id: string, revision: number, baseRevision: number): Work<Outcome> =>
    Effect.map(this.#wire.calls.act('restore', { id, revision, baseRevision }), (reply) => outcomeOf(reply.approvalUrl))
  readonly undo = (of: readonly string[]): Work<Outcome & { readonly review: string | undefined }> =>
    Effect.map(this.#wire.calls.act('undo', { of: [...of] }), (reply) => ({
      ...outcomeOf(reply.approvalUrl),
      review: reply.reviewUrl,
    }))
  readonly #export = (id: string, format: DownloadFormat, more: ExportOptions): Work<DownloadReady> => {
    const { encoding, ...options } = more
    return Effect.map(
      this.#wire.calls.act('download', { id, limit: oldNumbersAtOnce, ...options, format: encoding ?? format }),
      (reply) => ({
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
      }),
    )
  }
  readonly download: (
    id: string,
    format: 'office' | 'pdf' | 'png' | 'csv' | 'original',
    more: DownloadOptions,
  ) => Work<DownloadReady> = this.#export
  static exportOf(papers: Papers) {
    return papers.#export
  }
  readonly stillHold = (id: string, baseRevision: number, inputs: readonly Outdated[] = []): Work<Outcome> => {
    const reviewed = inputs
      .filter((n) => n.confirmable === true)
      .map(({ place, lastKnown }) => ({ place, value: lastKnown }))
    return this.#wire.calls.act('fetch', { id, what: 'outline', limit: 1 }).pipe(
      Effect.flatMap(({ request, seen }) =>
        this.#wire.calls.act('edit', {
          id,
          request,
          seen: [seen],
          baseRevision,
          edits: [{ edit: 'confirmResults', oldIsFine: true, reviewed }],
        }),
      ),
      Effect.map((reply) => outcomeOf(reply.approvalUrl)),
    )
  }
  readonly decide = (id: string, decisions: readonly { readonly item: string; readonly choice: string }[]): Work =>
    Effect.asVoid(this.#wire.calls.act('decide', { id, decisions: [...decisions] }))
  readonly letAgentDecide = (draft: string, isOn: boolean): Work =>
    this.decide(draft, [{ item: draft, choice: isOn ? 'agent' : 'person' }])
  readonly followAgent: Effect.Effect<void> = Effect.suspend(() =>
    this.draft.refresh((key) => {
      const now = this.draft.of(key).view()
      return now.state === 'ready' && now.value.handedOver !== undefined
    }),
  )
  readonly merge = (id: string, draft: string, baseRevision: number, close: boolean, review?: string): Work<Merged> =>
    Effect.map(
      this.#wire.calls.act('merge', {
        id,
        draft,
        baseRevision,
        close,
        ...(review === undefined ? {} : { review }),
      }),
      (reply) => ({ ...outcomeOf(reply.approvalUrl), status: reply.status, notes: reply.notes ?? [] }),
    )

  readonly #content = (id: string, place: string): Work<Content> =>
    Effect.map(this.#wire.calls.act('fetch', { id, what: 'content', place, limit: 200 }), (reply) => ({
      text: reply.text ?? [],
      rows: (reply.cells ?? []).map((row, down) => ({
        key: `row ${down}`,
        cells: row.map((shown, across) => ({ key: `column ${across}`, shown })),
      })),
      more: reply.next !== undefined,
    }))
  readonly #history = (id: string): Work<readonly PastChange[]> =>
    Effect.gen({ self: this }, function* () {
      let changes: readonly PastChange[] = [],
        after: string | undefined
      for (let page = 0; page < pages; page++) {
        const reply = yield* this.#wire.calls.act('fetch', {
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
    })
  readonly #compare = (
    id: string,
    since: number,
    revision: number,
    draft?: string,
    soon?: (page: Comparison) => void,
  ): Work<Comparison> =>
    Effect.gen({ self: this }, function* () {
      const differences: Difference[] = []
      let after: string | undefined
      for (;;) {
        const reply = yield* this.#wire.calls.act('fetch', {
          id,
          what: 'comparison',
          since,
          revision,
          limit: 500,
          ...(after === undefined ? {} : { after }),
          ...(draft === undefined ? {} : { draft }),
        })
        if (reply.revision !== revision || (after !== undefined && after === reply.next))
          return yield* Effect.fail(
            new Failure({
              reason: 'changed_since',
              message: 'The comparison changed. Open it again',
            }),
          )
        differences.push(...(reply.differences ?? []))
        after = reply.next
        if (after === undefined) return { differences, more: false, total: differences.length }
        soon?.({
          differences: [...differences],
          more: true,
          ...(reply.differenceCount === undefined ? {} : { total: reply.differenceCount }),
        })
      }
    })
  readonly #draft = (file: string, draft: string): Work<Draft> =>
    Effect.gen({ self: this }, function* () {
      const reply = yield* this.#wire.calls.act('fetch', { id: file, what: 'draft', draft, limit: 500 }),
        { clashes = [], fileRevision = reply.revision } = reply,
        sides =
          clashPlaces(clashes).length === 0
            ? undefined
            : yield* this.#sides(file, draft, clashes, fileRevision, reply.revision)
      return {
        id: draft,
        review: reply.review,
        title: reply.title,
        revision: reply.revision,
        fileRevision,
        state: reply.draftState,
        mayDecide: reply.youMay === 'decide',
        handedOver: reply.handedOver,
        alsoIn: reply.alsoIn ?? [],
        notes: reply.notes ?? [],
        sides,
        places:
          sides === undefined ? reviewed(clashes, [], new Map()) : reviewed(clashes, sides.differences, sides.now),
      }
    })
  readonly #held = (id: string, draft: string, place: string, after: string): Work<HeldPlaces> =>
    Effect.map(
      this.#wire.calls.act('fetch', { id, what: 'draft', draft, place, after, limit: heldAtOnce }),
      ({ clashes = [], next }) => ({ places: clashes.map(heldPlace), next }),
    )
  readonly #sides = (
    file: string,
    draft: string,
    clashes: readonly Clash[],
    main: number,
    revision: number,
  ): Work<Sides> =>
    Effect.gen({ self: this }, function* () {
      const of = [main, revision, ...clashes.map(({ item }) => item)].join(' '),
        before = this.draft.of(`${file} ${draft}`).view()
      if (before.state === 'ready' && before.value.sides?.of === of) return before.value.sides
      const { differences } = yield* this.#compare(file, 0, revision, draft),
        changed = new Set(differences.map((d) => d.place)),
        now = yield* Effect.forEach(
          clashPlaces(clashes).slice(0, mostPlaces),
          (place) =>
            Effect.gen({ self: this }, function* () {
              const main = yield* this.#shownAt(file, place),
                inDraft = changed.has(place) ? undefined : yield* this.#shownAt(file, place, draft)
              return [place, { main, draft: inDraft }] as const
            }),
          { concurrency: together },
        )
      return { of, differences, now: new Map(now) }
    })
  readonly #shownAt = (id: string, place: string, draft?: string): Work<Shown | undefined> =>
    this.#wire.calls
      .act('fetch', { id, what: 'content', place, limit: 6, ...(draft === undefined ? {} : { draft }) })
      .pipe(
        Effect.map(({ cells = [], text }) => {
          const [row = []] = cells,
            [only] = row
          return cells.length === 1 && row.length === 1
            ? { cell: only, text: undefined }
            : {
                cell: undefined,
                text:
                  cells.length === 0 ? text?.[0]?.text : cells.map((all) => all.map(wordsOf).join(', ')).join(' / '),
              }
        }),
        Effect.catchTag('Failure', (failure) =>
          failure.reason === 'offline' ? Effect.fail(failure) : Effect.succeed(undefined),
        ),
      )
}
