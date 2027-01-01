import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn, joins } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('P10 W01 protects chosen Word fields, lets an editor fill them and returns the file to normal editing [cap:CMD-DOCUMENT-FORM] [cap:DO-54]', async () => {
  const current = await ownList()
  const site = await Site.open({
    announced: { ...current, announced: { ...current.announced, 'edit document control': '2026-12-23' } },
  })
  try {
    const acme = await site.found(),
      { boss } = acme
    const mia = await joins(site.office, acme, 'filler', 'editor')
    const id = idIn(await boss.do('create', { type: 'document', title: 'Request form', in: acme.shared }))
    await boss.edit(id, [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: ['Decision: ', 'Repeated: ', 'Locked: '].map((paragraph) => ({ paragraph })),
      },
    ])
    const options = [
      { value: 'new', label: 'Waiting' },
      { value: 'ok', label: 'Approved' },
    ]
    await boss.edit(
      id,
      [1, 2, 3].map((n) => ({ edit: 'control', at: 'paragraph ' + n, options, selected: 'new' })),
    )
    const agent = await agentOf(boss)
    const result = Schema.Struct({
      objects: Schema.Array(
        Schema.Struct({
          text: Schema.String,
          documentControl: Schema.Struct({ access: Schema.optional(Schema.String) }),
        }),
      ),
    })
    const read = async () => {
      const all: string[] = []
      for (const n of [1, 2, 3]) {
        const row = Schema.decodeUnknownSync(result)(await agent.read(id, { what: 'object', place: 'paragraph ' + n }))
          .objects[0]
        all.push(`${row?.text ?? ''} ${row?.documentControl.access ?? 'open'}`)
      }
      return all
    }
    const limit = { timeout: 8000 }
    const opened = async (who: typeof boss) => {
      const { page } = await site.as(who, '/files/' + id, { width: 1600, height: 980 })
      await page.getByRole('textbox', { name: 'Document', exact: true }).waitFor(limit)
      const button = (name: string) => page.getByRole('button', { name, exact: true })
      const item = async (name: string) => {
        await button('Insert').click(limit)
        return page.getByRole('menuitem', { name, exact: true })
      }
      return { page, button, item }
    }
    const owner = await opened(boss)
    const start = await owner.item('Protected form')
    expect(await start.count()).toBe(1)
    await start.click(limit)
    const box = (name: string) => owner.page.getByRole('textbox', { name, exact: true })
    const tick = (name: string) => owner.page.getByRole('checkbox', { name, exact: true })
    const protect = owner.button('Protect form')
    expect(await protect.isDisabled(limit)).toBe(true)
    await tick('Decision: Waiting').check(limit)
    await tick('Repeated: Waiting').check(limit)
    await box('Binding 1').fill('two words', limit)
    expect(await protect.isDisabled(limit)).toBe(true)
    await box('Binding 1').fill('decision', limit)
    await box('Binding 2').fill('decision', limit)
    await protect.click(limit)
    await until(read, ['Decision: Waiting fill', 'Repeated: Waiting fill', 'Locked: Waiting fixed'], 8)

    const editor = await opened(mia)
    const choices = await editor.item('Choice or status')
    expect(await choices.isDisabled(limit)).toBe(true)
    await editor.page.getByRole('menuitem', { name: 'Protected form', exact: true }).click(limit)
    expect(await editor.button('Stop protection').count()).toBe(0)
    const answer = editor.page.getByRole('combobox', { name: 'decision', exact: true })
    expect(await answer.count()).toBe(1)
    await answer.selectOption({ label: 'Approved' }, limit)
    await editor.button('Save answers').click(limit)
    const filled = ['Decision: Approved fill', 'Repeated: Approved fill', 'Locked: Waiting fixed']
    await until(read, filled, 8)

    await (await editor.item('Protected form')).click(limit)
    await answer.selectOption({ label: 'Waiting' }, limit)
    await owner.page.reload()
    await (await owner.item('Protected form')).click(limit)
    await owner.button('Stop protection').click(limit)
    await until(read, ['Decision: Approved open', 'Repeated: Approved open', 'Locked: Waiting open'], 8)
    await editor.page.getByText('The document changed. Reopen the form to continue.', { exact: true }).waitFor(limit)
    expect(await editor.button('Save answers').isDisabled(limit)).toBe(true)
  } finally {
    await site.close()
  }
}, 180000)
