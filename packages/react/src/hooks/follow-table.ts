import { Schema } from 'effect'
import type { HasMargin } from '@office/draw'
import { Lifetime } from '@office/draw/editor'
import type { WorkHost } from '../connection/file-connection.ts'
import { isSaved } from '../connection/standing.ts'
import { report } from '../connection/failure.ts'

type Host = WorkHost<HasMargin>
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
  let scheduled: (() => void) | undefined
  let reading = false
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
    if (source.revision <= seen || reading || scheduled !== undefined) return
    const revision = source.revision
    scheduled = life.after(450, () => {
      scheduled = undefined
      if (
        model.view().revision !== revision ||
        !isSaved(model.view()) ||
        deck.view().revision !== slide.revision ||
        !isSaved(deck.view())
      ) {
        check()
        return
      }
      reading = true
      deck.ask('fetch', { id: slide.id, what: 'trace', place: at, only: 'linked', limit: 500 }, Trace).then(
        (answer) => {
          reading = false
          if (!life.open) return
          const latest = model.view(),
            target = deck.view()
          if (
            latest.revision !== revision ||
            target.revision !== slide.revision ||
            !isSaved(latest) ||
            !isSaved(target)
          ) {
            check()
            return
          }
          const states = new Map(answer.sources.map((l) => [l.link, l]))
          if (
            answer.revision !== slide.revision ||
            [...start.keys].some((id) => {
              const link = states.get(id)
              return link?.id !== artifact || (link.state !== 'current' && link.state !== 'changed')
            })
          ) {
            stop()
            return
          }
          seen = revision
          if (![...start.keys].some((id) => states.get(id)?.state === 'changed')) {
            checked(revision)
            return
          }
          pending = revision
          if (!refresh(revision)) stop()
        },
        (error: unknown) => {
          report(error, stop)
        },
      )
    })
  }
  life.follow(model.subscribe, check)
  life.follow(deck.subscribe, check)
  check()
  return life.close
}
