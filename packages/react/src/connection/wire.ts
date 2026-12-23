import { z } from 'zod'
import { roles, type Role } from '@office/core'
import { Calls } from './calls.ts'
import type { Door } from './door.ts'
import { failureFrom, unreadable } from './failure.ts'

export interface Snapshot {
  readonly bytes: Uint8Array
  readonly revision: number
  readonly title: string
  readonly role: Role
  readonly ownerControls?: boolean
  readonly signed: boolean
  readonly uploaded: boolean
}
export interface SourceFile {
  readonly file: Blob
  readonly title: string
  readonly pages: number | undefined
}
export interface Chosen {
  readonly name: string
  readonly size: number
  readonly bytes: () => Promise<Uint8Array>
}

export type AskToOpen = (open: (password: string) => Promise<void>) => Promise<boolean>
export interface LockedCopy {
  readonly name: string
  readonly file: Blob
}

const Headers = z.object({ revision: z.string(), generation: z.string(), title: z.string(), role: z.enum(roles) })

export class Wire {
  readonly door: Door
  readonly calls: Calls
  readonly ticket: () => Promise<string>
  constructor(door: Door, calls: Calls, ticket: () => Promise<string>) {
    this.door = door
    this.calls = calls
    this.ticket = ticket
  }
  readonly snapshot = async (id: string): Promise<Snapshot> => {
    const answer = await this.calls.send({ method: 'GET', path: `/v1/files/${encodeURIComponent(id)}/snapshot` })
    const said = Headers.safeParse({
      revision: answer.header('x-office-revision'),
      generation: answer.header('x-office-generation'),
      title: answer.header('x-office-title') ?? '',
      role: answer.header('x-office-role') ?? 'viewer',
    })
    if (!said.success) throw unreadable()
    this.calls.heardGeneration(said.data.generation)
    return {
      bytes: await answer.bytes(),
      revision: Number(said.data.revision),
      title: decodeURIComponent(said.data.title),
      role: said.data.role,
      ownerControls: answer.header('x-office-owner-controls') === 'yes',
      signed: answer.header('x-office-signed') === 'yes',
      uploaded: answer.header('x-office-uploaded') === 'yes',
    }
  }
  readonly source = async (id: string): Promise<SourceFile> => {
    const answer = await this.calls.send({ method: 'GET', path: `/v1/sources/${encodeURIComponent(id)}` }),
      pages = answer.header('x-office-pages')
    return {
      file: new Blob([new Uint8Array(await answer.bytes())], { type: answer.header('content-type') ?? '' }),
      title: decodeURIComponent(answer.header('x-office-title') ?? ''),
      pages: pages === undefined ? undefined : Number(pages),
    }
  }
  readonly openUpload = async (id: string, password: string): Promise<void> => {
    await (
      await this.calls.send({
        method: 'POST',
        path: `/v1/uploads/${encodeURIComponent(id)}/password`,
        body: JSON.stringify({ password }),
      })
    ).bytes()
  }
  readonly orAsksPassword = async <T>(
    upload: string,
    make: () => Promise<T>,
    askToOpen?: AskToOpen,
  ): Promise<T | undefined> =>
    make().catch(async (error: unknown) => {
      if (askToOpen === undefined || failureFrom(error).reason !== 'password_needed') throw error
      return (await askToOpen((password) => this.openUpload(upload, password))) ? make() : undefined
    })
  readonly lockedCopy = async (url: string, password: string): Promise<LockedCopy> => {
    const answer = await this.calls.send({
        method: 'POST',
        path: url.replace('?', '/password?'),
        body: JSON.stringify({ password }),
      }),
      name = /filename\*=UTF-8''([^;]+)/.exec(answer.header('content-disposition') ?? '')?.[1]
    if (name === undefined) throw unreadable()
    return { name: decodeURIComponent(name), file: new Blob([new Uint8Array(await answer.bytes())]) }
  }
  readonly edits = async (id: string): Promise<ReadonlySet<string>> =>
    new Set((await this.calls.act('fetch', { id, what: 'edits' })).edits?.map(({ name }) => name))
  readonly font = async (file: string): Promise<Uint8Array> =>
    (await this.calls.send({ method: 'GET', path: `/fonts/${encodeURIComponent(file)}` })).bytes()
  readonly sendFile = async (file: Chosen, into?: string): Promise<string> => {
    const { check, wait } = Calls.callerOf(this.calls)
    const { uploadId, url, arrived } = await this.calls.act('upload', {
      name: file.name,
      size: file.size,
      ...(into === undefined ? {} : { in: into }),
    })
    if (!arrived && url !== undefined) {
      const body = await wait(() => file.bytes())
      check()
      await (await this.calls.send({ method: 'PUT', path: url, body, type: 'application/octet-stream' })).bytes()
    }
    check()
    return uploadId
  }
}
