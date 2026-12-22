import { expect, it } from 'vitest'
import { openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { agentOf, good, idIn } from './test-office.ts'

it('W04 T13 finds word breaks in the installed section command and disables dictionary overrides [cap:DO-26] [cap:CMD-DOCUMENT-SET-SECTION]', async () => {
  const files = await openFiles()
  try {
    const { boss, origin } = files
    const id = idIn(await boss.do('create', { type: 'document', title: 'Proofing' }))
    const author = await agentOf(boss)
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'A long association' }] },
      { edit: 'setSection', section: 'all', hyphenation: { language: 'en-US', zone: 0, exceptions: ['as-sociation'] } },
    ])
    await withInstalledClient(async (connect) => {
      const client = connect(author, origin)
      const operation = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.setSection' }))
        .operations?.[0]
      expect(operation?.does).toContain('hyphenation')
      const outline = async () => good(await client.act('fetch', { id, what: 'outline' }))
      const before = await outline()
      const summary = (result: typeof before) => result.outline?.find((row) => row.place === 'section 1')?.title
      expect(summary(before)).toContain('as-sociation')
      const change = good(
        client.prepare('edit', {
          id,
          baseRevision: before.revision,
          request: before.request,
          seen: [before.seen],
          changeId: author.changeId(),
          edits: [{ edit: 'setSection', section: 'all', hyphenation: null }],
        }),
      )
      const sent = good(await change.send())
      expect(sent.change).toBeDefined()
      expect(good(await change.send()).change).toBe(sent.change)
      expect(summary(await outline())).not.toContain('hyphenation')
      good(await client.act('undo', { of: [idIn(sent, 'change')], changeId: author.changeId() }))
      expect(summary(await outline())).toEqual(summary(before))
    })
  } finally {
    await files.close()
  }
}, 120_000)
