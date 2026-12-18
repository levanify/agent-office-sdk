import { defineEdit } from '@office/core'
import { UpdatedLinks, updatedLinks, UpdateInput, updateReasons } from '../../changing/link-updates.ts'
import { linksThere } from '../../changing/margin-asks.ts'
import { marginTouches } from '../../changing/margin-changes.ts'
import type { HasMargin, WritesMargin } from '../../model/margin.ts'
import { marginUndo } from './put-margin-back.ts'

export const updateLinks = defineEdit<HasMargin, WritesMargin>()({
  name: 'updateLinks', version: 1, role: 'editor', says: 'Take the newest numbers from the files that this one links to',
  input: UpdateInput,
  stored: UpdatedLinks,
  refuses: updateReasons,
  resolve: updatedLinks,
  check: (file, { links }) => linksThere(file, links.map((l) => l.id)),
  touches: (file, { links }) => marginTouches(file, { links: links.map((l) => ({ id: l.id, to: l })) }),
  apply: (file, { links }) => { const here = links.map((l) => ({ ...l, at: file.margin.links.find((x) => x.id === l.id)?.at ?? l.at })); return marginUndo(file, { links: here.map((l) => ({ id: l.id, to: l })), texts: here.map((l) => ({ at: l.at, text: l.shown })) }) },
  example: { links: 'all' },
})
