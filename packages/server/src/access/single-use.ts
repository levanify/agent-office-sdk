import { ownData } from '@office/core'
import type { DatabaseTrouble } from '../store/db/trouble.ts'
import { createCipheriv, createDecipheriv, createHash, randomBytes } from 'node:crypto'
import { Effect, Schema } from 'effect'
import { door } from '../store/together/door.ts'
import { freshKey, printOf, type Database } from '../store/together/transaction.ts'

const cipher = 'aes-256-gcm',
  start = 12,
  seal = 16
const keyFrom = (token: string): Buffer => createHash('sha256').update(`sealed with ${token}`).digest()
function sealed(token: string, kind: string, text: string): string {
  const begins = randomBytes(start),
    its = createCipheriv(cipher, keyFrom(token), begins).setAAD(Buffer.from(kind)),
    body = Buffer.concat([its.update(text, 'utf8'), its.final()])
  return Buffer.concat([begins, its.getAuthTag(), body]).toString('base64url')
}
function opened(token: string, kind: string, text: string): string {
  const all = Buffer.from(text, 'base64url'),
    its = createDecipheriv(cipher, keyFrom(token), all.subarray(0, start), { authTagLength: seal })
      .setAAD(Buffer.from(kind))
      .setAuthTag(all.subarray(start, start + seal))
  return Buffer.concat([its.update(all.subarray(start + seal)), its.final()]).toString('utf8')
}

export class SingleUse<T> {
  readonly #database: Database
  readonly #kind: string
  readonly #seconds: number
  readonly #holds: Schema.Codec<T, unknown>
  constructor(database: Database, kind: string, seconds: number, holds: Schema.Codec<T, unknown>) {
    this.#database = database
    this.#kind = kind
    this.#seconds = seconds
    this.#holds = holds
  }

  readonly keep = (what: T): Effect.Effect<string, DatabaseTrouble> =>
    Effect.gen({ self: this }, function* () {
      const token = freshKey('one')
      yield* this.#database.atTheDoor((tx) =>
        tx.tell(door.keepOnce, {
          print: printOf(token),
          kind: this.#kind,
          sealed: sealed(token, this.#kind, JSON.stringify(what)),
          seconds: this.#seconds,
        }),
      )
      return token
    })
  take(token: string): Effect.Effect<T | undefined, DatabaseTrouble> {
    return Effect.gen({ self: this }, function* () {
      const found = yield* this.#database.atTheDoor((tx) =>
        tx.one(door.takeOnce, { print: printOf(token), kind: this.#kind }),
      )
      return found === undefined
        ? undefined
        : ownData(Schema.fromJsonString(this.#holds))(opened(token, this.#kind, found.sealed))
    })
  }
}
