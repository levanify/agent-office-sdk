import * as Schema from 'effect/Schema'
import { oneBy } from '../define/one-by.ts'
import { Change } from '../changes/change.ts'
import { roles } from '../define/role.ts'
import { listOf, record, told } from '../define/ids.ts'

const SentEdit = record({
  edit: Schema.String.check(Schema.isMaxLength(60)),
  version: Schema.Int.check(Schema.isGreaterThan(0)),
  recorded: Schema.Unknown,
})
const turn = Schema.Natural
const person = told({
  id: Schema.String,
  name: Schema.String,
  colour: Schema.String,
  connection: Schema.String,
  place: Schema.optional(Schema.String),
})
export type PersonHere = typeof person.Type

export const FromBrowser = oneBy('kind', [
  record({
    kind: Schema.Literal('hello'),
    id: Schema.String.check(Schema.isMaxLength(200)),
    draft: Schema.optional(Schema.String.check(Schema.isMaxLength(200))),
    revision: Schema.optional(Schema.Natural),
    connection: Schema.optional(Schema.String.check(Schema.isMaxLength(200))),
    version: Schema.optional(Schema.String.check(Schema.isMaxLength(40))),
    ticket: Schema.String.check(Schema.isMaxLength(500)),
  }),
  record({
    kind: Schema.Literal('watch'),
    version: Schema.optional(Schema.String.check(Schema.isMaxLength(40))),
    ticket: Schema.String.check(Schema.isMaxLength(500)),
  }),
  record({
    kind: Schema.Literal('change'),
    turn,
    baseRevision: Schema.Natural,
    changeId: Schema.String.check(Schema.isMaxLength(100)),
    edits: listOf(SentEdit),
    says: Schema.optional(Schema.String.check(Schema.isMaxLength(100_000))),
  }),
  record({ kind: Schema.Literal('hold'), turn, place: Schema.String.check(Schema.isMaxLength(20_000)) }),
  record({ kind: Schema.Literal('release'), turn }),
  record({ kind: Schema.Literal('here'), place: Schema.String.check(Schema.isMaxLength(20_000)) }),
])
export type FromBrowser = typeof FromBrowser.Type

const nowEvery = Schema.optional(Schema.Int.check(Schema.isGreaterThan(0)))
export const FromServer = oneBy('kind', [
  told({
    kind: Schema.Literal('welcome'),
    connection: Schema.String,
    revision: Schema.Int,
    role: Schema.Literals(roles),
    title: Schema.String,
    generation: Schema.String,
    people: listOf(person),
    missed: Schema.optional(listOf(Change)),
    reload: Schema.Boolean,
    version: Schema.optional(Schema.String),
    nowEvery,
  }),
  told({ kind: Schema.Literal('changed'), change: Change, yours: Schema.optional(turn) }),
  told({
    kind: Schema.Literal('refused'),
    turn,
    refused: Schema.String,
    message: Schema.String,
    by: Schema.optional(Schema.String),
    place: Schema.optional(Schema.String),
  }),
  told({ kind: Schema.Literal('held'), turn }),
  told({ kind: Schema.Literal('holding'), place: Schema.String, by: Schema.optional(person) }),
  told({ kind: Schema.Literal('people'), people: listOf(person) }),
  told({ kind: Schema.Literal('watching'), nowEvery }),
  told({ kind: Schema.Literal('now'), revision: Schema.optional(Schema.Int) }),
  told({ kind: Schema.Literal('files'), workspaces: listOf(Schema.String) }),
  told({
    kind: Schema.Literal('closed'),
    why: Schema.Literals(['no_access', 'deleted', 'restored', 'maintenance', 'moved']),
    tooLarge: Schema.optional(Schema.Boolean),
  }),
])
export type FromServer = typeof FromServer.Type
