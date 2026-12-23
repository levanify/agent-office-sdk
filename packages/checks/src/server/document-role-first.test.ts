import type { DocumentEdit } from '@office/doc'
import { expect, it } from 'vitest'
import { openFiles } from './changed-in-office.ts'
import { agentOf, idIn, joins, numberIn } from './test-office.ts'

it('P05 P10 checks the role of a commenter before looking for the text to delete in a document [cap:DO-64]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, office, acme } = files
    const id = idIn(await boss.do('create', { type: 'document', title: 'Interview', in: acme.shared }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Public answer' }] }])
    const reviewer = await agentOf(await joins(office, acme, 'reviewer', 'commenter')),
      missing = { edit: 'deleteBlocks', blocks: ['paragraph 90'] } satisfies DocumentEdit,
      note = { edit: 'addComment', at: 'paragraph 1', text: 'Is this right?' } satisfies DocumentEdit
    expect(await mia.tryEdit(id, [missing])).not.toHaveProperty('refused', 'not_allowed')
    expect(await reviewer.tryEdit(id, [missing])).toHaveProperty('refused', 'not_allowed')
    expect(await reviewer.tryEdit(id, [note, missing])).toHaveProperty('refused', 'not_allowed')
    expect(numberIn(await boss.read(id, { what: 'outline' }))).toBe(1)
  } finally {
    await files.close()
  }
}, 120000)
