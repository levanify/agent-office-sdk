import { z } from 'zod'
import type { Travels } from '../store/db/travelling.data.ts'
import { travels } from '../store/db/travelling.data.ts'

const Table = z.enum([...travels, 'person'])
export const archiveFile = 'archive.sealed', keysFile = 'keys.sealed', peopleFile = 'people.json'
const Sealed = z.object({ key: z.string(), nonce: z.string(), tag: z.string(), data: z.string() }).readonly()
export const KeysOutside = z.object({ form: z.literal(1), archive: z.string(), organisation: z.string(), sealed: Sealed }).readonly()
export const KeysInside = z.object({ locks: z.array(z.string()).readonly(), receipt: z.string(), openingPrint: z.string() }).readonly()
export const Begin = z.object({ organisation: z.object({ id: z.string(), name: z.string(), made_at: z.string() }).readonly(), migrations: z.array(z.string()).readonly() }).readonly()
export type Begin = z.infer<typeof Begin>
export const Rows = z.object({ table: Table, rows: z.array(z.string()).readonly() }).readonly()
export type Rows = z.infer<typeof Rows>
export const StoredFile = z.object({ path: z.string(), parts: z.number(), size: z.number() }).readonly()
export type StoredFile = z.infer<typeof StoredFile>
export const End = z.object({ rows: z.record(z.string(), z.number()).readonly(), files: z.number() }).readonly()
export type End = z.infer<typeof End>
export const Paths = z.object({ path: z.string().nullish(), original: z.string().nullish() })
export const withPaths: ReadonlySet<Travels | 'person'> = new Set<Travels | 'person'>(['artifact', 'snapshot', 'source_file', 'given_copy'])
const One = z.strictObject({ person: z.string(), name: z.string(), emailBefore: z.string(), administrator: z.boolean(), signsInAs: z.email().nullable() }).readonly()
export const People = z.strictObject({ organisation: z.string(), approvedBy: z.string(), people: z.array(One).readonly() }).readonly()
export type People = z.infer<typeof People>
