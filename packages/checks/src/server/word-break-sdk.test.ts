import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { agentOf, good, idIn, joins } from './test-office.ts'

it('W04 T13 finds word breaks in the installed section command and disables dictionary overrides [cap:DO-26] [cap:CMD-DOCUMENT-SET-SECTION]', async () => {
  const files = await openFiles()
  try {
    const { boss } = files
    const id = idIn(await boss.do('create', { type: 'document', title: 'Proofing', in: files.acme.shared }))
    const author = await agentOf(boss)
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'A long association' }] },
      { edit: 'setSection', section: 'all', hyphenation: { language: 'en-US', zone: 0, exceptions: ['as-sociation'] } },
    ])
    await withInstalledClient(async (connect) => {
      const client = connect(author)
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
      const viewer = connect(await agentOf(await joins(files.office, files.acme, 'reader', 'viewer')))
      const basis = good(await viewer.act('fetch', { id, what: 'outline' }))
      const properties = Schema.decodeUnknownSync(
        Schema.Struct({ properties: Schema.Record(Schema.String, Schema.Unknown) }),
      )(operation?.schema).properties
      const rows = [
        {
          surface: 'sdk',
          operation: 'discover automatic word breaks',
          expected: ['editor', 'allowed', true],
          actual: [operation?.role, operation?.permission, Object.hasOwn(properties, 'hyphenation')],
        },
        {
          surface: 'sdk',
          operation: 'viewer cannot read custom spelling',
          expected: false,
          actual: JSON.stringify(basis).includes('as-sociation'),
        },
      ]
      for (const row of rows) expect(row.actual).toEqual(row.expected)
      process.stdout.write('WORD_SDK_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    })
  } finally {
    await files.close()
  }
}, 120_000)
