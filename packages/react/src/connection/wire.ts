import { Result, Schema } from 'effect'
import { readAs, roles, type Role } from '@office/core'
import { Calls } from './calls.ts'
import type { Door } from './door.ts'
import { unreadable } from './failure.ts'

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

const Headers = Schema.Struct({
  revision: Schema.String,
  generation: Schema.String,
  title: Schema.String,
  role: Schema.Literals(roles),
})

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
    const said = readAs(Headers, {
      revision: answer.header('x-office-revision'),
      generation: answer.header('x-office-generation'),
      title: answer.header('x-office-title') ?? '',
      role: answer.header('x-office-role') ?? 'viewer',
    })
    if (Result.isFailure(said)) throw unreadable()
    this.calls.heardGeneration(said.success.generation)
    return {
      bytes: await answer.bytes(),
      revision: Number(said.success.revision),
      title: decodeURIComponent(said.success.title),
      role: said.success.role,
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
