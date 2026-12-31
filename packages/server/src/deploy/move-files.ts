import { Schema } from 'effect'
import type { Travels } from '../store/db/travelling.data.ts'
import { travels } from '../store/db/travelling.data.ts'

const Table = Schema.Literals([...travels, 'person'])
export const archiveFile = 'archive.sealed',
  keysFile = 'keys.sealed'
const Sealed = Schema.Struct({ key: Schema.String, nonce: Schema.String, tag: Schema.String, data: Schema.String })
export const KeysOutside = Schema.Struct({
  form: Schema.Literal(1),
  archive: Schema.String,
  organisation: Schema.String,
  sealed: Sealed,
})
export const KeysInside = Schema.Struct({
  locks: Schema.Array(Schema.String),
  receipt: Schema.String,
  openingPrint: Schema.String,
})
export const Begin = Schema.Struct({
  organisation: Schema.Struct({ id: Schema.String, name: Schema.String, made_at: Schema.String }),
  migrations: Schema.Array(Schema.String),
})
export type Begin = typeof Begin.Type
export const Rows = Schema.Struct({ table: Table, rows: Schema.Array(Schema.String) })
export type Rows = typeof Rows.Type
export const StoredFile = Schema.Struct({ path: Schema.String, parts: Schema.Finite, size: Schema.Finite })
export type StoredFile = typeof StoredFile.Type
export const End = Schema.Struct({ rows: Schema.Record(Schema.String, Schema.Finite), files: Schema.Finite })
export type End = typeof End.Type
export const Paths = Schema.Struct({
  path: Schema.optional(Schema.NullOr(Schema.String)),
  original: Schema.optional(Schema.NullOr(Schema.String)),
})
export const withPaths: ReadonlySet<Travels | 'person'> = new Set<Travels | 'person'>([
  'artifact',
  'snapshot',
  'source_file',
  'given_copy',
])
