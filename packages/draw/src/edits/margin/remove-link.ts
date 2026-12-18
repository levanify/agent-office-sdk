import { defineEdit, listOf, record, refuse } from '@office/core'
import { z } from 'zod'
import { At, linksAt, linksThere } from '../../changing/margin-asks.ts'
import { marginTouches } from '../../changing/margin-changes.ts'
import { LinkId, type HasMargin, type WritesMargin } from '../../model/margin.ts'
import { marginUndo } from './put-margin-back.ts'

export const removeLink = defineEdit<HasMargin, WritesMargin>()({
  name: 'removeLink', version: 1, role: 'editor', says: 'Cut the connection to the other file. The number stays, as if typed',
  input: z.strictObject({ at: At.describe('The place of the linked number, or the ID of the link') }),
  stored: record({ links: listOf(LinkId) }),
  refuses: ['deleted', 'missing_number'],
  results: 'not read',
  resolve: (file, { at }) => {
    const found = linksAt(file, at)
    if (found.length === 0) return refuse('deleted', `There is no linked number at ${at}`)
    return found.some((l) => l.value === null) ? refuse('missing_number', 'This linked number has no value to keep. Type one in its place') : { links: found.map((l) => l.id) }
  },
  check: (file, { links }) => linksThere(file, links),
  touches: (file, { links }) => marginTouches(file, { links: links.map((id) => ({ id, to: null })) }),
  apply: (file, { links }) => marginUndo(file, { links: links.map((id) => ({ id, to: null })) }),
  example: { at: 'Revenue!B8' },
})
