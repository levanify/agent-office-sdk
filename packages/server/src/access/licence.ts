import type { DatabaseTrouble } from '../store/db/trouble.ts'
import { createPublicKey, type KeyObject } from 'node:crypto'
import { readAs, isRefusal, refuse, type Refusal } from '@office/core'
import { compactVerify, errors } from 'jose'
import { Effect, Result, Schema } from 'effect'
import { licenceTime, type LicenceTime } from '../store/licence-time.ts'
import type { Database } from '../store/together/transaction.ts'
import {
  judge,
  keptFor,
  look,
  noticeText,
  refusalText,
  type Kept,
  type Licence,
  type Standing,
} from './licence-rule.ts'

export type { Licence, Standing }
export const licenceKind = 'office-licence'
const Signed = Schema.Struct({
  id: Schema.String.check(Schema.isMinLength(1)),
  customer: Schema.String.check(Schema.isMinLength(1)),
  issued: Schema.String.check(Schema.makeFilter((text) => !Number.isNaN(Date.parse(text)))),
  lastDay: Schema.String.check(
    Schema.isPattern(/^\d{4}-\d{2}-\d{2}$/),
    Schema.makeFilter((text) => !Number.isNaN(Date.parse(text))),
  ),
})

function keyFrom(text: string): KeyObject | Refusal {
  try {
    return createPublicKey(text)
  } catch {
    return refuse(
      'unsupported',
      'The public key for licences cannot be read. It is text that begins with "-----BEGIN PUBLIC KEY-----"',
    )
  }
}
export const readLicence = Effect.fn('readLicence')(function* (
  file: string,
  publicKey: string,
): Effect.fn.Return<Licence | Refusal, DatabaseTrouble> {
  const key = keyFrom(publicKey),
    notOurs = (): Refusal =>
      refuse(
        'invalid',
        'This licence file is not from us, or it was changed on the way. Use the file exactly as you received it, or ask for it again',
      )
  if (isRefusal(key)) return key
  return yield* Effect.tryPromise({
    try: () => compactVerify(file.replace(/\s/g, ''), key, { algorithms: ['EdDSA'] }),
    catch: (error) => error,
  }).pipe(
    Effect.flatMap(({ payload, protectedHeader }) =>
      Effect.try({
        try: () => {
          const read = readAs(Signed, JSON.parse(new TextDecoder().decode(payload)))
          return protectedHeader.typ === licenceKind && Result.isSuccess(read) ? read.success : notOurs()
        },
        catch: (error) => error,
      }),
    ),
    Effect.catchIf(
      (error) => error instanceof errors.JOSEError || error instanceof SyntaxError,
      () => Effect.succeed(notOurs()),
    ),
    Effect.orDie,
  )
})

const keptIn = (row: LicenceTime): Kept => ({
  issued: row.issued.getTime(),
  latest: row.latest.getTime(),
  ahead:
    row.ahead_last === null || row.ahead_seconds === null
      ? undefined
      : { last: row.ahead_last.getTime(), held: row.ahead_seconds * 1000 },
})
export class LicenceWatch {
  readonly licence: Licence
  readonly #database: Database
  readonly #now: () => Date
  #kept: Kept
  constructor(licence: Licence, database: Database, now: () => Date) {
    this.licence = licence
    this.#database = database
    this.#now = now
    this.#kept = keptFor(licence, undefined)
  }

  readonly keepTime = (): Effect.Effect<void, DatabaseTrouble> =>
    Effect.gen({ self: this }, function* () {
      const { licence } = this,
        clock = this.#now().getTime()
      this.#kept = yield* this.#database.atTheDoor((tx) =>
        Effect.gen(function* () {
          const row = yield* tx.one(licenceTime.hold, { issued: new Date(licence.issued) })
          if (row === undefined) throw new Error('The database gave nothing back')
          const { issued, latest, ahead } = look(keptFor(licence, keptIn(row)), clock)
          yield* tx.tell(licenceTime.keep, {
            issued: new Date(issued),
            latest: new Date(latest),
            aheadLast: ahead === undefined ? null : new Date(ahead.last),
            aheadSeconds: ahead === undefined ? null : ahead.held / 1000,
          })
          return { issued, latest, ahead }
        }),
      )
    })
  standing(): Standing {
    return judge(this.licence, this.#kept, this.#now().getTime())
  }
  refusal(): Refusal | undefined {
    return this.standing().state === 'ended' ? refuse('not_allowed', refusalText(this.licence)) : undefined
  }
  notice(isAdministrator: boolean): string | undefined {
    const its = this.standing()
    return isAdministrator
      ? noticeText(this.licence, its, this.#now().getTime())
      : its.state === 'ended'
        ? refusalText(this.licence)
        : undefined
  }
}
