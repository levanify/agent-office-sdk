import { refuse } from '@office/core'
import type { OldVersion } from '@office/server'
import { z } from 'zod'

const Asked = z.record(z.string(), z.unknown()), Edits = z.array(Asked), Results = z.array(Asked)
const renamed = (body: Readonly<Record<string, unknown>>, from: string, to: string): Readonly<Record<string, unknown>> => {
  const { [from]: value, ...rest } = body
  return value === undefined ? body : { ...rest, [to]: value }
}
export const inventedVersions: readonly OldVersion[] = [
  {
    version: '2024-02-01', replaced: '2025-03-01', ends: '2028-01-31',
    request: (action, input) => (action === 'search' ? renamed(Asked.parse(input), 'text', 'words') : input),
    reply: (action, reply) => (action === 'search' ? renamed(reply, 'found', 'hits') : reply),
    refusal: (_action, { refused, message }) => refuse(refused === 'missing' ? 'gone' : refused, message),
  },
  {
    version: '2025-03-01', replaced: '2026-12-19',
    request: (action, input) => {
      const asked = Asked.parse(input)
      return action === 'search' ? renamed(asked, 'words', 'query') : action === 'edit' ? { ...asked, edits: Edits.parse(asked['edits']).map((e) => (e['edit'] === 'writeCells' ? { ...renamed(e, 'cells', 'values'), edit: 'setCells' } : e)) } : asked
    },
    reply: (action, reply) => (action === 'search' ? renamed({ ...reply, results: Results.parse(reply['results']).map((r) => renamed(r, 'title', 'name')) }, 'results', 'found') : reply),
    refusal: (_action, { refused, message }) => refuse(refused === 'not_found' ? 'missing' : refused, message),
  },
]
