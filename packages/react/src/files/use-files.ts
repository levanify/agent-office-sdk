import { useState } from 'react'
import type { Failure } from '../connection/failure.ts'
import { report } from '../connection/failure.ts'
import type { Entry, Outcome } from '../connection/library.ts'
import { useConnection } from '../hooks/use-office.ts'

export interface Sending { readonly name: string; readonly failure: Failure | undefined }
export interface Uploads { readonly sending: readonly Sending[]; readonly send: (files: readonly File[], into: string | undefined) => void; readonly clear: () => void }
const together = 3

export function useUploads(onSent: (ids: readonly string[]) => void): Uploads {
  const { library, say } = useConnection(), [sending, setSending] = useState<readonly Sending[]>([])
  const one = async (file: File, into: string | undefined): Promise<string | undefined> => {
    const made = await library.upload({ name: file.name, size: file.size, bytes: async () => new Uint8Array(await file.arrayBuffer()) }, into)
    setSending((now) => now.filter((s) => s.name !== file.name))
    for (const note of made.notes) say(`${file.name}: ${note}`)
    return made.id
  }
  const all = async (files: readonly File[], into: string | undefined): Promise<void> => {
    let ids: readonly string[] = []
    for (let at = 0; at < files.length; at += together) ids = [...ids, ...(await Promise.all(files.slice(at, at + together).map((file) => one(file, into).catch((error: unknown) => { report(error, (failure) => { setSending((now) => now.map((s) => s.name === file.name ? { ...s, failure } : s)) }); return undefined })))).filter((id) => id !== undefined)]
    onSent(ids)
  }
  const send = (files: readonly File[], into: string | undefined): void => {
    setSending((now) => [...now.filter((s) => s.failure === undefined), ...files.map(({ name }) => ({ name, failure: undefined }))])
    void all(files, into)
  }
  return { sending, send, clear: () => { setSending((now) => now.filter((s) => s.failure === undefined)) } }
}

export function useMoving(): (entries: readonly Entry[], into: Entry, from: string, to: string) => Promise<void> {
  const { library, follow, say } = useConnection()
  return async (entries, into, from, to) => {
    const moving = entries.filter((entry) => entry.id !== into.id), says = `Moved ${moving.length === 1 ? `"${moving[0]?.title ?? ''}"` : `${moving.length} items`} to "${into.title}"`
    if (moving.length === 0) return
    if (from === to) { follow(await library.move(moving, into.id, to), () => { say(says) }); return }
    let outcomes: readonly Outcome[] = []
    for (const entry of moving) outcomes = [...outcomes, await library.moveToWorkspace(entry, to)]
    follow(outcomes, () => { say(says) })
  }
}
