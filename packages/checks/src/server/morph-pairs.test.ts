import { actionClient, type OfficeActionClient } from '@office/core'
import type { DeckEdit } from '@office/deck'
import { expect, it } from 'vitest'
import { openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, good, idIn } from './test-office.ts'

it('D06 T13 T16 pairs two named shapes through the installed SDK, HTTP and MCP and retries without a second rename [cap:SL-40] [cap:CMD-DECK-SET-SLIDE]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, acme, origin } = files
    const writer = await agentOf(mia)
    const match = { from: 'Slide 1/Cost', to: 'Slide 2/Income', renameBoth: '!!Profit' }
    const edit: DeckEdit = { edit: 'setSlide', slide: 'Slide 2', transition: 'morph', matches: [match] }
    const run = async (api: OfficeActionClient) => {
      const id = idIn(await boss.do('create', { type: 'deck', title: 'Named pairs', in: acme.shared }))
      for (const [slide, name] of [
        ['Slide 1', 'Cost'],
        ['Slide 2', 'Income'],
      ]) {
        await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
        await boss.edit(id, [
          { edit: 'addShape', kind: 'rect', slide, name, position: { x: 120, y: 80, width: 180, height: 90 } },
        ])
      }
      const schema = good(await api.act('fetch', { id, what: 'capabilities', place: 'deck.setSlide' })).operations?.[0]
        ?.schema
      expect(JSON.stringify(schema)).toContain('renameBoth')
      const read = async (place: string) => good(await api.act('fetch', { id, what: 'content', place }))
      const before = await read(match.to)
      const prepare = (command: DeckEdit) =>
        good(
          api.prepare('edit', {
            id,
            edits: [command],
            baseRevision: before.revision,
            request: before.request,
            seen: [before.seen],
            changeId: writer.changeId(),
            exactRevision: true,
          }),
        )
      const invalid: DeckEdit = { ...edit, matches: [match, match] }
      expect(await prepare(invalid).send()).toHaveProperty('refused', 'invalid')
      expect((await read(match.to)).revision).toEqual(before.revision)
      const pending = prepare(edit),
        saved = good(await pending.send())
      expect(good(await pending.send()).change).toEqual(saved.change)
      const named = await read('Slide 2/!!Profit')
      expect(named.text?.[0]?.id).toEqual(before.text?.[0]?.id)
      expect(named.text?.[0]?.morph).toEqual({ match: 'name', from: 'Slide 1/!!Profit' })
      good(await api.act('undo', { of: [idIn(saved, 'change')], changeId: writer.changeId() }))
      expect((await read(match.to)).text?.[0]?.id).toEqual(before.text?.[0]?.id)
    }
    await withInstalledClient((make) => run(make(writer)))
    await run(actionClient((name, body) => overHttp(writer, origin).caller.send(name, body)))
    await run(actionClient((name, body) => overMcp(writer, origin).send(name, body)))
  } finally {
    await files.close()
  }
}, 120000)
