import type { DelimitedInput } from '@office/core'
import { Array as List, Deferred, Effect } from 'effect'
import { begin } from '@office/draw/editor/effect'
import { useReducer } from 'react'
import type { Entry } from '../connection/library.ts'
import type { AskToOpen } from '../connection/locked-files.ts'
import { settled, type Work } from '../connection/page-runner.ts'
import { useConnection } from '../hooks/use-office.ts'
import { nothingSent, uploading, type Locked, type Uploading, type UploadNews } from './uploading.ts'

export interface Uploads extends Uploading {
  readonly send: (files: readonly File[], into: string | undefined, settings?: DelimitedInput) => void
  readonly clear: () => void
}
const together = 3

interface Sent {
  readonly name: string
  readonly id: string
  readonly draft: string | undefined
}
const askToOpen =
  (name: string, tell: (news: UploadNews) => void): AskToOpen =>
  (open) =>
    Effect.suspend(() => {
      const answer = Deferred.makeUnsafe<boolean>()
      const file: Locked = {
        name,
        open: (password) =>
          Effect.map(open(password), () => {
            Deferred.doneUnsafe(answer, Effect.succeed(true))
          }),
        leave: () => {
          Deferred.doneUnsafe(answer, Effect.succeed(false))
        },
      }
      tell({ now: 'locked', file })
      const isAnswered = Effect.sync(() => {
        tell({ now: 'answered', file })
      })
      return Effect.ensuring(Deferred.await(answer), isAnswered)
    })
const someTogether = (
  files: readonly File[],
  one: (file: File) => Effect.Effect<Sent | undefined>,
): Effect.Effect<readonly Sent[]> =>
  Effect.map(
    Effect.forEach(List.chunksOf(files, together), (some) => Effect.forEach(some, one, { concurrency: together })),
    (sent) => sent.flat().filter((one) => one !== undefined),
  )

export function useUploads(onOne: (id: string, draft: string | undefined) => void): Uploads {
  const { library, say } = useConnection(),
    [state, tell] = useReducer(uploading, undefined, nothingSent)
  const send = (files: readonly File[], into: string | undefined, settings?: DelimitedInput): void => {
    const one = (file: File): Effect.Effect<Sent | undefined> => {
      const { name, size } = file,
        bytes = () => file.arrayBuffer().then((all) => new Uint8Array(all))
      return library.upload({ name, size, bytes }, into, settings, askToOpen(name, tell)).pipe(
        Effect.map((made) => {
          tell({ now: 'arrived', name })
          for (const note of made?.notes ?? []) say(`${name}: ${note}`)
          return made?.id === undefined ? undefined : { name, id: made.id, draft: made.draft }
        }),
        settled,
        Effect.catchTag('Failure', (failure) =>
          Effect.sync(() => {
            tell({ now: 'failed', name, failure })
            return undefined
          }),
        ),
      )
    }
    tell({ now: 'sends', names: files.map(({ name }) => name) })
    begin(
      Effect.map(someTogether(files, one), (sent) => {
        const [first, another] = sent
        if (first !== undefined && another === undefined) onOne(first.id, first.draft)
        else
          tell({
            now: 'cameBack',
            files: sent.flatMap(({ name, id, draft }) => (draft === undefined ? [] : [{ name, file: id, draft }])),
          })
      }),
    )
  }
  return {
    ...state,
    send,
    clear: () => {
      tell({ now: 'cleared' })
    },
  }
}

export function useMoving(): (entries: readonly Entry[], into: Entry, from: string, to: string) => Work {
  const { library, follow, say, sayMoved } = useConnection()
  return (entries, into, from, to) => {
    const moving = entries.filter((entry) => entry.id !== into.id),
      says = `Moved ${moving.length === 1 ? `"${moving[0]?.title ?? ''}"` : `${moving.length} items`} to "${into.title}"`
    if (moving.length === 0) return Effect.void
    if (from === to)
      return Effect.map(library.move(moving, into.id, to), (outcome) => {
        follow(outcome, (changes) => {
          sayMoved(says, changes)
        })
      })
    return Effect.map(
      Effect.forEach(moving, (entry) => library.moveToWorkspace(entry, to)),
      (outcomes) => {
        follow(outcomes, () => {
          say(says)
        })
      },
    )
  }
}
