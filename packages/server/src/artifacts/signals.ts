import { Effect, Schema } from 'effect'
import { isRefusal, type Refusal } from '@office/core'
import { RestsOn } from '../store/sent.ts'

const How = Schema.Literals(['save', 'source', 'look'])
export type How = typeof How.Type
const Wanted = Schema.Struct({
  artifact: Schema.String,
  branch: Schema.String,
  how: How,
  agreedBy: Schema.optional(Schema.String),
})
export type Wanted = typeof Wanted.Type
const Shows = Schema.Struct({
  says: Schema.String,
  items: Schema.Array(Schema.Struct({ name: Schema.String, detail: Schema.String })),
})
export type Shows = typeof Shows.Type
const Refused = Schema.declare((it): it is Refusal => isRefusal(it)),
  Work = Schema.declare((it): it is Effect.Effect<void> => Effect.isEffect(it))

export class NeedMore extends Schema.TaggedError<NeedMore, { readonly brand: unique symbol }>()('NeedMore', {
  wanted: Schema.Array(Wanted),
}) {}
export class NeedsPerson extends Schema.TaggedError<NeedsPerson, { readonly brand: unique symbol }>()('NeedsPerson', {
  shows: Shows,
  based: Schema.String,
  rests: RestsOn,
}) {}
export class NeedsDraft extends Schema.TaggedError<NeedsDraft, { readonly brand: unique symbol }>()('NeedsDraft', {
  refusal: Refused,
}) {}
export class Stopped extends Schema.TaggedError<Stopped, { readonly brand: unique symbol }>()('Stopped', {
  refusal: Refused,
}) {}
export class NeedsRoom extends Schema.TaggedError<NeedsRoom, { readonly brand: unique symbol }>()('NeedsRoom', {
  weight: Schema.Finite,
  refusal: Refused,
}) {}
export class NeedsWorker extends Schema.TaggedError<NeedsWorker, { readonly brand: unique symbol }>()('NeedsWorker', {
  go: Work,
}) {}
