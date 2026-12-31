import { Effect, Schema } from 'effect'
import type { HasMargin } from '@office/draw'
import { Lifetime } from '@office/draw/editor'
import { begin } from '@office/draw/editor/effect'
import type { WorkHost } from '../connection/file-connection.ts'
import { isSaved } from '../connection/standing.ts'
import { fromPromise, settled, type Work } from '../connection/page-runner.ts'

type Host = WorkHost<HasMargin>
type Found = 'moved' | 'lost' | 'current' | 'changed'
const untilCalm = 450
const Trace = Schema.Struct({
  revision: Schema.Int,
  sources: Schema.Array(
    Schema.Struct({
      link: Schema.optional(Schema.String),
      id: Schema.optional(Schema.String),
      state: Schema.optional(Schema.String),
    }),
  ),
})
function binding(deck: Host, at: string, artifact: string) {
  const links = deck.view().reader.margin.links.filter((link) => link.at.startsWith(at + '/'))
  const revision = links[0]?.revision
  if (revision === undefined || links.some((link) => link.artifact !== artifact || link.revision !== revision))
    return undefined
  return {
    revision,
    identity: JSON.stringify(links.map((l) => [l.id, l.at, l.address])),
    keys: new Set<string>(links.map((l) => l.id)),
  }
}
interface Update {
  readonly model: Host
  readonly deck: Host
  readonly at: string
  readonly refresh: (revision: number) => boolean
  readonly checked: (revision: number) => void
  readonly paused: () => void
}
export function followTable({ model, deck, at, refresh, checked, paused }: Update): () => void {
  const life = new Lifetime()
  const stop = (): void => {
    if (life.open) {
      life.close()
      paused()
    }
  }
  const artifact = model.view().id
  const start = binding(deck, at, artifact)
  if (start === undefined || start.revision !== model.view().revision) {
    stop()
    return life.close
  }
  let applied: number = start.revision,
    seen: number = applied
  let pending: number | undefined
  let isLooking = false
  const foundAt = (revision: number, slide: ReturnType<Host['view']>): Work<Found> => {
    const isStill = (): boolean =>
      model.view().revision === revision &&
      deck.view().revision === slide.revision &&
      isSaved(model.view()) &&
      isSaved(deck.view())
    const asked = { id: slide.id, what: 'trace', place: at, only: 'linked', limit: 500 }
    return Effect.suspend(() =>
      isStill()
        ? Effect.map(
            fromPromise(() => deck.ask('fetch', asked, Trace)),
            (answer): Found => {
              if (!isStill()) return 'moved'
              const states = new Map(answer.sources.map((l) => [l.link, l])),
                own = [...start.keys].map((id) => states.get(id))
              if (
                answer.revision !== slide.revision ||
                own.some((link) => link?.id !== artifact || (link.state !== 'current' && link.state !== 'changed'))
              )
                return 'lost'
              return own.some((link) => link?.state === 'changed') ? 'changed' : 'current'
            },
          )
        : Effect.succeed('moved'),
    )
  }
  const act = (found: Found, revision: number): void => {
    if (found === 'moved') check()
    else if (found === 'lost') stop()
    else {
      seen = revision
      if (found === 'current') checked(revision)
      else {
        pending = revision
        if (!refresh(revision)) stop()
      }
    }
  }
  const check = (): void => {
    if (!life.open) return
    const source = model.view(),
      slide = deck.view()
    if (
      !source.connected ||
      !slide.connected ||
      source.ended !== undefined ||
      slide.ended !== undefined ||
      !['editor', 'owner'].includes(slide.role) ||
      source.lost.length > 0 ||
      slide.lost.length > 0
    ) {
      stop()
      return
    }
    if (!isSaved(source) || !isSaved(slide)) return
    const now = binding(deck, at, artifact)
    if (now?.identity !== start.identity) {
      stop()
      return
    }
    if (pending !== undefined) {
      if (now.revision !== pending) {
        stop()
        return
      }
      applied = pending
      pending = undefined
      checked(applied)
    }
    if (now.revision !== applied) {
      stop()
      return
    }
    if (source.revision <= seen || isLooking) return
    const { revision } = source
    isLooking = true
    begin(
      Effect.match(Effect.delay(settled(foundAt(revision, slide)), untilCalm), {
        onSuccess: (found) => {
          isLooking = false
          act(found, revision)
        },
        onFailure: stop,
      }),
      life,
    )
  }
  life.follow(model.subscribe, check)
  life.follow(deck.subscribe, check)
  check()
  return life.close
}
