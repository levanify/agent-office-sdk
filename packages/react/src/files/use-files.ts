import type { DelimitedInput } from '@office/core'
import { useState } from 'react'
import type { Failure } from '../connection/failure.ts'
import { report } from '../connection/failure.ts'
import type { Entry, Outcome } from '../connection/library.ts'
import type { AskToOpen } from '../connection/locked-files.ts'
import { useConnection } from '../hooks/use-office.ts'

export interface Sending {
  readonly name: string
  readonly failure: Failure | undefined
}
export interface CameBack {
  readonly name: string
  readonly file: string
  readonly draft: string
}
export interface Locked {
  readonly name: string
  readonly open: (password: string) => Promise<void>
  readonly leave: () => void
}
export interface Uploads {
  readonly sending: readonly Sending[]
  readonly back: readonly CameBack[]
  readonly locked: readonly Locked[]
  readonly send: (files: readonly File[], into: string | undefined, settings?: DelimitedInput) => void
  readonly clear: () => void
}
const together = 3

interface Sent {
  readonly name: string
  readonly id: string
  readonly draft: string | undefined
}
export function useUploads(onOne: (id: string, draft: string | undefined) => void): Uploads {
  const { library, say } = useConnection(),
    [sending, setSending] = useState<readonly Sending[]>([]),
    [back, setBack] = useState<readonly CameBack[]>([]),
    [locked, setLocked] = useState<readonly Locked[]>([])
  const askToOpen =
    (name: string): AskToOpen =>
    async (open) => {
      const { promise, resolve } = Promise.withResolvers<boolean>()
      const its: Locked = {
        name,
        open: async (password) => {
          await open(password)
          resolve(true)
        },
        leave: () => {
          resolve(false)
        },
      }
      setLocked((now) => [...now, its])
      const isOpen = await promise
      setLocked((now) => now.filter((one) => one !== its))
      return isOpen
    }
  const one = async (file: File, into: string | undefined, settings?: DelimitedInput): Promise<Sent | undefined> => {
    const made = await library.upload(
      { name: file.name, size: file.size, bytes: async () => new Uint8Array(await file.arrayBuffer()) },
      into,
      settings,
      askToOpen(file.name),
    )
    setSending((now) => now.filter((s) => s.name !== file.name))
    if (made === undefined) return undefined
    for (const note of made.notes) say(`${file.name}: ${note}`)
    return made.id === undefined ? undefined : { name: file.name, id: made.id, draft: made.draft }
  }
  const all = async (files: readonly File[], into: string | undefined, settings?: DelimitedInput): Promise<void> => {
    let sent: readonly Sent[] = []
    for (let at = 0; at < files.length; at += together)
      sent = [
        ...sent,
        ...(
          await Promise.all(
            files.slice(at, at + together).map((file) =>
              one(file, into, settings).catch((error: unknown) => {
                report(error, (failure) => {
                  setSending((now) => now.map((s) => (s.name === file.name ? { ...s, failure } : s)))
                })
                return undefined
              }),
            ),
          )
        ).filter((one) => one !== undefined),
      ]
    const [first, another] = sent
    if (first !== undefined && another === undefined) onOne(first.id, first.draft)
    else
      setBack((now) => [
        ...now,
        ...sent.flatMap(({ name, id, draft }) => (draft === undefined ? [] : [{ name, file: id, draft }])),
      ])
  }
  const send = (files: readonly File[], into: string | undefined, settings?: DelimitedInput): void => {
    setSending((now) => [
      ...now.filter((s) => s.failure === undefined),
      ...files.map(({ name }) => ({ name, failure: undefined })),
    ])
    void all(files, into, settings)
  }
  return {
    sending,
    back,
    locked,
    send,
    clear: () => {
      setBack([])
      setSending((now) => now.filter((s) => s.failure === undefined))
    },
  }
}

export function useMoving(): (entries: readonly Entry[], into: Entry, from: string, to: string) => Promise<void> {
  const { library, follow, say, sayMoved } = useConnection()
  return async (entries, into, from, to) => {
    const moving = entries.filter((entry) => entry.id !== into.id),
      says = `Moved ${moving.length === 1 ? `"${moving[0]?.title ?? ''}"` : `${moving.length} items`} to "${into.title}"`
    if (moving.length === 0) return
    if (from === to) {
      follow(await library.move(moving, into.id, to), (changes) => {
        sayMoved(says, changes)
      })
      return
    }
    let outcomes: readonly Outcome[] = []
    for (const entry of moving) outcomes = [...outcomes, await library.moveToWorkspace(entry, to)]
    follow(outcomes, () => {
      say(says)
    })
  }
}
