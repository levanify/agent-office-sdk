import { defineEdit, listOf, record, refuse } from '@office/core'
import { z } from 'zod'
import { At } from '../../changing/margin-asks.ts'
import { marginTouches } from '../../changing/margin-changes.ts'
import { SourceId, type HasMargin, type WritesMargin } from '../../model/margin.ts'
import { marginUndo } from './put-margin-back.ts'

export const removeSource = defineEdit<HasMargin, WritesMargin>()({
  name: 'removeSource', version: 1, role: 'editor', says: 'Take the sources away from a place',
  input: z.strictObject({ at: At.describe('The place, or the ID of one source') }),
  stored: record({ sources: listOf(SourceId) }),
  refuses: ['deleted'],
  results: 'not read',
  resolve: (file, { at }) => { const anchor = file.anchorFor(at), found = file.margin.sources.filter((s) => s.id === at || s.at === anchor); return found.length === 0 ? refuse('deleted', `There is no source at ${at}`) : { sources: found.map((s) => s.id) } },
  check: (file, { sources }) => (sources.every((id) => file.margin.sources.some((s) => s.id === id)) ? undefined : refuse('deleted', 'That source is not there any more. Read the file again')),
  touches: (file, { sources }) => marginTouches(file, { sources: sources.map((id) => ({ id, to: null })) }),
  apply: (file, { sources }) => marginUndo(file, { sources: sources.map((id) => ({ id, to: null })) }),
  example: { at: 'Revenue!B9' },
})
