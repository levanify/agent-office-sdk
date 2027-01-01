import { Effect, Result, Schema } from 'effect'
import { readAs, roles, type Role } from '@office/core'
import type { Calls } from './calls.ts'
import type { Door } from './door.ts'
import { unreadable } from './failure.ts'
import { fromPromise, type Work } from './page-runner.ts'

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
  readonly ticket: Work<string>
  constructor(door: Door, calls: Calls, ticket: Work<string>) {
    this.door = door
    this.calls = calls
    this.ticket = ticket
  }
  readonly snapshot = (id: string): Work<Snapshot> =>
    Effect.flatMap(
      this.calls.send({ method: 'GET', path: `/v1/files/${encodeURIComponent(id)}/snapshot` }),
      ({ header, bytes }) => {
        const said = readAs(Headers, {
          revision: header('x-office-revision'),
          generation: header('x-office-generation'),
          title: header('x-office-title') ?? '',
          role: header('x-office-role') ?? 'viewer',
        })
        if (Result.isFailure(said)) return Effect.fail(unreadable())
        const { revision, generation, title, role } = said.success
        this.calls.heardGeneration(generation)
        return Effect.succeed({
          bytes,
          revision: Number(revision),
          title: decodeURIComponent(title),
          role,
          ownerControls: header('x-office-owner-controls') === 'yes',
          signed: header('x-office-signed') === 'yes',
          uploaded: header('x-office-uploaded') === 'yes',
        })
      },
    )
  readonly source = (id: string): Work<SourceFile> =>
    Effect.map(
      this.calls.send({ method: 'GET', path: `/v1/sources/${encodeURIComponent(id)}` }),
      ({ header, bytes }) => {
        const pages = header('x-office-pages')
        return {
          file: new Blob([new Uint8Array(bytes)], { type: header('content-type') ?? '' }),
          title: decodeURIComponent(header('x-office-title') ?? ''),
          pages: pages === undefined ? undefined : Number(pages),
        }
      },
    )
  readonly edits = (id: string): Work<ReadonlySet<string>> =>
    Effect.map(this.calls.act('fetch', { id, what: 'edits' }), ({ edits }) => new Set(edits?.map(({ name }) => name)))
  readonly font = (file: string): Work<Uint8Array> =>
    Effect.map(this.calls.send({ method: 'GET', path: `/fonts/${encodeURIComponent(file)}` }), ({ bytes }) => bytes)
  readonly sendFile = (file: Chosen, into?: string): Work<string> =>
    Effect.suspend(() =>
      this.calls.caller()(
        Effect.gen({ self: this }, function* () {
          const { uploadId, url, arrived } = yield* this.calls.act('upload', {
            name: file.name,
            size: file.size,
            ...(into === undefined ? {} : { in: into }),
          })
          if (!arrived && url !== undefined) {
            const body = yield* fromPromise(() => file.bytes())
            yield* this.calls.send({ method: 'PUT', path: url, body, type: 'application/octet-stream' })
          }
          return uploadId
        }),
      ),
    )
}
