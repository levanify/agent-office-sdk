import { Effect } from 'effect'
import { useState, type ReactNode } from 'react'
import { actions } from '@office/core'
import { Part, Press, Tick, useRead, type SeenLink } from '@office/draw/editor'
import { asked, beginWith, type Asked } from '@office/draw/editor/effect'
import { addressOf } from '../model/address.ts'
import type { DeckView } from './deck-view.ts'
import { updateLinks } from './raw-edits.ts'

interface Item {
  readonly at: string
  readonly label: string
  readonly links: readonly SeenLink[]
}
interface Review {
  readonly sources: readonly { readonly artifact: string; readonly revision: number }[]
  readonly changes: readonly {
    readonly id: string
    readonly place: string
    readonly from: string
    readonly before: string
    readonly now: string
  }[]
}
const anchor = ({ at }: SeenLink) => at.split('/').slice(0, 2).join('/')
const cannotCheck = (link: SeenLink) => link.gone || link.state === 'not_visible_to_you' || link.state === 'gone'
const sourceName = (items: readonly Item[]) =>
  Array.from(
    new Set(
      items
        .flatMap((item) => item.links)
        .map((l) => l.file ?? (l.state === 'not_visible_to_you' ? 'Restricted spreadsheet' : 'Unverified spreadsheet')),
    ),
  )
    .sort()
    .join(', ')
function status(links: readonly SeenLink[]): string {
  if (links.some(cannotCheck)) return 'Check access or range'
  if (links.some((l) => l.state === 'not_checked_yet')) return 'Not checked yet'
  const changes = links.filter((l) => l.state === 'changed')
  return changes.length === 0 ? 'Up to date' : changes.length + ' changed'
}
function review(view: DeckView, items: readonly Item[], revision: number): Asked<Review | undefined> {
  return Effect.gen(function* () {
    const { id } = view.host.view()
    const links = items.flatMap((item) => item.links)
    const pending = new Map(links.map((l) => [String(l.id), l]))
    const sources: Review['sources'][number][] = []
    const current = (artifact: string): Asked<number> =>
      Effect.map(
        asked(() => view.host.ask('fetch', { id: artifact, what: 'outline', limit: 1 }, actions.fetch.reply)),
        (reply) => reply.revision,
      )
    for (const artifact of new Set(links.map((l) => l.artifact)))
      sources.push({ artifact, revision: yield* current(artifact) })
    const changes: Review['changes'][number][] = []
    let after: string | undefined
    do {
      const page = yield* asked(() =>
        view.host.ask(
          'fetch',
          { id, what: 'trace', only: 'linked', limit: 500, ...(after === undefined ? {} : { after }) },
          actions.fetch.reply,
        ),
      )
      if (page.revision !== revision) return undefined
      for (const step of page.sources ?? []) {
        if (step.link === undefined) continue
        const known = pending.get(step.link)
        if (known === undefined) continue
        if (known.artifact !== step.id || (step.state !== 'current' && step.state !== 'changed')) return undefined
        pending.delete(step.link)
        if (step.state === 'changed')
          changes.push({
            id: step.link,
            place: step.place,
            from: step.from,
            before: step.value ?? known.shown,
            now: step.now ?? '',
          })
      }
      after = page.next
    } while (after !== undefined && pending.size > 0)
    if (pending.size > 0) return undefined
    for (const source of sources) if ((yield* current(source.artifact)) !== source.revision) return undefined
    return { sources, changes }
  })
}
function Selection({
  view,
  items,
  revision,
}: {
  readonly view: DeckView
  readonly items: readonly Item[]
  readonly revision: number
}): ReactNode {
  const [result, show] = useState<Review | 'loading' | 'error'>()
  const blocked = items.some((item) => item.links.some(cannotCheck))
  const ready = typeof result === 'object' && !blocked ? result : undefined
  const inspect = (): void => {
    if (blocked) {
      show('error')
      return
    }
    show('loading')
    const report = (): void => {
      show('error')
    }
    beginWith(
      review(view, items, revision),
      (reviewed) => {
        show(reviewed ?? 'error')
      },
      report,
    )
  }
  const apply = (): void => {
    if (ready === undefined || view.host.view().revision !== revision) return
    show(undefined)
    view.edit(
      [
        updateLinks(
          items.map((i) => i.at),
          ready.sources,
        ),
      ],
      'Update selected links',
    )
  }
  const titles = new Map(items.flatMap((item) => item.links.map((l) => [String(l.artifact), l.file] as const)))
  const over = items.length > 500 || titles.size > 500
  return (
    <>
      <div className="ao-row">
        <Press says="Review selection" off={over || items.length === 0 || result === 'loading'} onPress={inspect} />
        <Press says="Update selection" look="main" off={ready === undefined} onPress={apply} />
      </div>
      {over ? <p>Review up to 500 objects and 500 spreadsheets at a time.</p> : null}
      {result === 'loading' ? <p role="status">Checking linked ranges…</p> : null}
      {result === 'error' || (blocked && result !== undefined) ? (
        <p role="status">Check access and linked ranges before trying again.</p>
      ) : null}
      {ready === undefined ? null : (
        <section aria-label="Proposed changes">
          {ready.sources.map(({ artifact, revision }) => (
            <p key={artifact}>
              {titles.get(artifact) ?? 'Spreadsheet'} · Revision {revision}
            </p>
          ))}
          {ready.changes.length === 0 ? (
            <p>No displayed values changed. Update to record the reviewed revisions.</p>
          ) : (
            ready.changes.map((change) => (
              <div className="ao-thread" key={change.id}>
                <b>{change.place}</b>
                <p className="ao-quiet">{change.from}</p>
                <p>
                  {change.before === '' ? null : <>{change.before} → </>}
                  <b>{change.now}</b>
                </p>
              </div>
            ))
          )}
        </section>
      )}
    </>
  )
}
export function LinkedObjects({
  view,
  links,
}: {
  readonly view: DeckView
  readonly links: readonly SeenLink[]
}): ReactNode {
  const [picked, setPicked] = useState<readonly string[]>([])
  const { revision, saved, items } = useRead(view.host, ({ revision, connected, unfinished, waiting, reader }) => ({
    revision,
    saved: connected && waiting === 0 && unfinished === 0,
    items: Array.from(Map.groupBy(links, anchor), ([at, links]) => ({
      at,
      label: addressOf(reader, at) ?? 'Deleted object',
      links,
    })),
  }))
  const selected = items.filter((i) => picked.includes(i.at))
  const groups = Map.groupBy(items, (item) => JSON.stringify([...new Set(item.links.map((l) => l.artifact))].sort()))
  return (
    <Part title="Review linked objects">
      {Array.from(groups, ([source, objects]) => (
        <div className="ao-thread" key={source}>
          <b>{sourceName(objects)}</b>
          {objects.map(({ at, label, links }) => (
            <div key={at}>
              <Tick
                says={label}
                on={picked.includes(at)}
                onTurn={(on) => {
                  setPicked(on ? [...picked, at] : picked.filter((id) => id !== at))
                }}
              />
              <p className="ao-quiet">
                {links.length === 1 ? '1 field' : links.length + ' fields'} · {status(links)}
              </p>
            </div>
          ))}
        </div>
      ))}
      {saved ? (
        <Selection key={JSON.stringify([revision, picked])} view={view} revision={revision} items={selected} />
      ) : (
        <p>Wait for the deck to finish saving before review.</p>
      )}
    </Part>
  )
}
