import { z } from 'zod'

export const seriousKinds = ['a wrong number', 'a damaged file', 'lost work', 'something shown to the wrong person', 'a false approval'] as const
export type Serious = (typeof seriousKinds)[number]
const Words = z.string().trim().min(1).max(4_000), Id = z.string().regex(/^[a-z0-9][a-z0-9-]{2,80}$/)

const FromPeople = z.strictObject({
  id: Id, sender: z.enum(['person', 'nightly run']), did: Words, expected: Words, happened: Words,
  crashed: z.boolean(), serious: z.enum(seriousKinds).nullable(),
  file: z.strictObject({ path: z.string().regex(/^[^/\\]+$/, 'Only the name. The file lies beside the report').refine((name) => name !== '..' && name !== '.'), mayBeShared: z.literal(true) }).readonly().nullable(),
  fromOutside: z.boolean(), lookedAt: z.boolean(),
}).readonly().refine((report) => !report.fromOutside || report.lookedAt, { path: ['lookedAt'], error: 'A report from outside goes to an agent only after one of us has read it' })

const Place = z.string().regex(/^(packages\/[a-z]+|app)\/src\/[a-z0-9/.-]+\.tsx?:\d+$/, 'Name the file and the line of our own code, and nothing else')
const FromProduct = z.strictObject({
  id: Id, sender: z.literal('product'), version: z.string().regex(/^\d+\.\d+\.\d+$/), error: z.string().regex(/^[A-Za-z][A-Za-z_]{2,60}$/, 'The name of the error, without its text. The text may hold what somebody wrote'),
  thrownAt: z.array(Place).max(20).readonly(), edits: z.array(z.string().regex(/^[a-z][A-Za-z]{2,40}$/, 'The name of an edit, without what it changed')).max(50).readonly(), serious: z.enum(seriousKinds).nullable(),
}).readonly()

export const Report = z.union([FromPeople, FromProduct])
export type Report = z.infer<typeof Report>
export type PeoplesReport = z.infer<typeof FromPeople>

export const crashed = (report: Report): boolean => report.sender === 'product' || report.crashed
export function readReport(text: string): Report {
  const content: unknown = z.json().parse(JSON.parse(text)), bySender = z.object({ sender: z.string() }).safeParse(content)
  return bySender.data?.sender === 'product' ? FromProduct.parse(content) : FromPeople.parse(content)
}
export const idFrom = (day: string, words: string): string => `${day}-${words.toLowerCase().replaceAll(/[^a-z0-9]+/g, '-').replaceAll(/^-|-$/g, '').slice(0, 50).replace(/-$/, '')}`
export const today = (): string => new Date(Date.now() - new Date().getTimezoneOffset() * 60_000).toISOString().slice(0, 10)
