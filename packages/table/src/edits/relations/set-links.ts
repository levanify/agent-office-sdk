import { defineEdit, listOf, record, refuse } from '@office/core'
import { z } from 'zod'
import { replaceLinks } from '../../model/link-change.ts'
import { recordId, type Base, type BaseReader } from '../../model/records.ts'
import { relationId, targets } from '../../model/relation.ts'
import { relationChange } from '../undo/restore-links.ts'

export const setLinks = defineEdit<BaseReader, Base>()({
  ...relationChange, name: 'setLinks', role: 'editor', says: 'Replace ordered links from one source record',
  stored: replaceLinks, input: record({ relation: z.string(), source: z.string(), targets: listOf(z.string()) }),
  example: { relation: 'l_1', source: 'r_1', targets: ['r_2'] },
  resolve: (state, input) => {
    const id = relationId.safeParse(input.relation), source = recordId.safeParse(input.source), after = targets.safeParse(input.targets)
    if (!id.success || !source.success || !after.success) return refuse('invalid', 'Supply valid IDs without duplicate targets')
    const before = state.relations.get(id.data)?.forward.get(source.data) ?? []
    return replaceLinks.parse({ kind: 'replace', id: id.data, source: source.data, before, after: after.data })
  },
})
