import { refuse } from '@office/core'
import type { OldVersion } from '@office/server'
import { Schema } from 'effect'

const Asked = Schema.Record(Schema.String, Schema.Unknown),
  Edits = Schema.Array(Asked),
  Results = Schema.Array(Asked)
const renamed = (
  body: Readonly<Record<string, unknown>>,
  from: string,
  to: string,
): Readonly<Record<string, unknown>> => {
  const { [from]: value, ...rest } = body
  return value === undefined ? body : { ...rest, [to]: value }
}
export const inventedVersions: readonly OldVersion[] = [
  {
    version: '2024-02-01',
    replaced: '2025-03-01',
    ends: '2028-01-31',
    request: (action, input) =>
      action === 'search' ? renamed(Schema.decodeUnknownSync(Asked)(input), 'text', 'words') : input,
    reply: (action, reply) => (action === 'search' ? renamed(reply, 'found', 'hits') : reply),
    refusal: (_action, { refused, message }) => refuse(refused === 'missing' ? 'gone' : refused, message),
  },
  {
    version: '2025-03-01',
    replaced: '2026-12-19',
    request: (action, input) => {
      const asked = Schema.decodeUnknownSync(Asked)(input)
      return action === 'search'
        ? renamed(asked, 'words', 'query')
        : action === 'edit'
          ? {
              ...asked,
              edits: Schema.decodeUnknownSync(Edits)(asked['edits']).map((e) =>
                e['edit'] === 'writeCells' ? { ...renamed(e, 'cells', 'values'), edit: 'setCells' } : e,
              ),
            }
          : asked
    },
    reply: (action, reply) =>
      action === 'search'
        ? renamed(
            {
              ...reply,
              results: Schema.decodeUnknownSync(Results)(reply['results']).map((r) => renamed(r, 'title', 'name')),
            },
            'results',
            'found',
          )
        : reply,
    refusal: (_action, { refused, message }) => refuse(refused === 'not_found' ? 'missing' : refused, message),
  },
]
