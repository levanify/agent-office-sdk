import { Result, Schema } from 'effect'
import { taking, readAs } from '@office/core'

export const seriousKinds = [
  'a wrong number',
  'a damaged file',
  'lost work',
  'something shown to the wrong person',
  'a false approval',
] as const
export type Serious = (typeof seriousKinds)[number]
const Words = Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(4_000)),
  Id = Schema.String.check(Schema.isPattern(/^[a-z0-9][a-z0-9-]{2,80}$/))

const FromPeople = taking({
  id: Id,
  sender: Schema.Literals(['person', 'nightly run']),
  did: Words,
  expected: Words,
  happened: Words,
  crashed: Schema.Boolean,
  serious: Schema.NullOr(Schema.Literals(seriousKinds)),
  file: Schema.NullOr(
    taking({
      path: Schema.String.check(
        Schema.isPattern(/^[^/\\]+$/, { message: 'Only the name. The file lies beside the report' }),
        Schema.makeFilter((name) => name !== '..' && name !== '.'),
      ),
      mayBeShared: Schema.Literal(true),
    }),
  ),
  fromOutside: Schema.Boolean,
  lookedAt: Schema.Boolean,
}).check(
  Schema.makeFilter((report) => !report.fromOutside || report.lookedAt, {
    path: ['lookedAt'],
    error: 'A report from outside goes to an agent only after one of us has read it',
  }),
)

const Place = Schema.String.check(
  Schema.isPattern(/^(packages\/[a-z]+|app)\/src\/[a-z0-9/.-]+\.tsx?:\d+$/, {
    message: 'Name the file and the line of our own code, and nothing else',
  }),
)
const FromProduct = taking({
  id: Id,
  sender: Schema.Literal('product'),
  version: Schema.String.check(Schema.isPattern(/^\d+\.\d+\.\d+$/)),
  error: Schema.String.check(
    Schema.isPattern(/^[A-Za-z][A-Za-z_]{2,60}$/, {
      message: 'The name of the error, without its text. The text may hold what somebody wrote',
    }),
  ),
  thrownAt: Schema.Array(Place).check(Schema.isMaxLength(20)),
  edits: Schema.Array(
    Schema.String.check(
      Schema.isPattern(/^[a-z][A-Za-z]{2,40}$/, { message: 'The name of an edit, without what it changed' }),
    ),
  ).check(Schema.isMaxLength(50)),
  serious: Schema.NullOr(Schema.Literals(seriousKinds)),
})

export const Report = Schema.Union([FromPeople, FromProduct])
export type Report = typeof Report.Type
export type PeoplesReport = typeof FromPeople.Type

export const crashed = (report: Report): boolean => report.sender === 'product' || report.crashed
export function readReport(text: string): Report {
  const content: unknown = Schema.decodeUnknownSync(Schema.Json)(JSON.parse(text)),
    bySender = readAs(Schema.Struct({ sender: Schema.String }), content)
  return Result.getOrUndefined(bySender)?.sender === 'product'
    ? Schema.decodeUnknownSync(FromProduct)(content)
    : Schema.decodeUnknownSync(FromPeople)(content)
}
export const idFrom = (day: string, words: string): string =>
  `${day}-${words
    .toLowerCase()
    .replaceAll(/[^a-z0-9]+/g, '-')
    .replaceAll(/^-|-$/g, '')
    .slice(0, 50)
    .replace(/-$/, '')}`
export const today = (): string =>
  new Date(Date.now() - new Date().getTimezoneOffset() * 60_000).toISOString().slice(0, 10)
