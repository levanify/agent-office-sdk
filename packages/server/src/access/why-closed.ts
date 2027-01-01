import { DateTime, Result, Schema } from 'effect'
import { readAs } from '@office/core'
import { Why } from '../store/together/ending.ts'
import { inWords } from './day-in-words.ts'
import { jsonFrom } from './json-from.ts'

interface Closed {
  readonly name: string
  readonly why: typeof Why.Type
  readonly at: Date
  readonly by: string | null
}
const Told = Schema.Struct({ name: Schema.String, why: Why, at: Schema.Finite, by: Schema.NullOr(Schema.String) })
const daysLocked = 30
export const untilGone = (closedAt: Date): Date =>
  DateTime.toDateUtc(DateTime.add(DateTime.fromDateUnsafe(closedAt), { days: daysLocked }))

export function whyClosed({ name, why, at, by }: Closed): string {
  switch (why) {
    case 'copying':
      return `${name} is being copied to another server. Try again in a few minutes`
    case 'arriving':
      return `${name} has arrived on this server, and is not open yet`
    case 'moved':
      return `${name} has moved to a server of its own${by === null ? '' : `. ${by} asked for that`}. Sign in there`
    case 'deleting':
      return `${name} has been deleted for good`
    case 'ended':
      return `${name} is closed, because its plan has ended. On ${inWords(untilGone(at))} everything in it is deleted for good. With a new plan it comes back as it was`
    case 'asked':
      return `${name} is closed, because ${by ?? 'an administrator'} asked to delete it on ${inWords(at)}. Until ${inWords(untilGone(at))} an administrator can sign in here and bring it back as it was. Then everything in it is deleted for good`
  }
}
export function closedFrom(told: string): string | undefined {
  const data = Result.getOrUndefined(readAs(Told, jsonFrom(Buffer.from(told))))
  return data === undefined ? undefined : whyClosed({ ...data, at: DateTime.toDateUtc(DateTime.makeUnsafe(data.at)) })
}
