import { Schema } from 'effect'

export const oneBy = <const Members extends readonly Schema.Top[]>(by: string, members: Members) =>
  Schema.Union(members, { mode: 'oneOf' }).annotate({ by })
