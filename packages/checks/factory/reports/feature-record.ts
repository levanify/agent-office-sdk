import { Schema } from 'effect'
import { taking } from '@office/core'
export const feature = taking({
  id: Schema.String,
  name: Schema.String,
  product: Schema.String,
  family: Schema.String,
  scope: Schema.String,
  status: Schema.String,
  tested: Schema.String,
  evidence: Schema.Array(Schema.String),
  gaps: Schema.Array(Schema.String),
  related: Schema.Array(Schema.String),
  criterion: Schema.String,
  owner: Schema.String,
  gate: Schema.String,
  published: Schema.String,
})
export type Feature = typeof feature.Type
