import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

async function show(page: Page) {
  await page.getByRole('button', { name: 'Layout', exact: true }).click()
  await page.getByRole('menuitem', { name: 'Paragraph', exact: true }).click()
  await page.getByRole('region', { name: 'Where the text stands' }).waitFor()
  const tasks = page.getByRole('region', { name: 'Tasks', exact: true })
  expect(await tasks.count()).toBe(1)
  return tasks
}

it('W02 checks only the second Confirm task and follows both children through a remote move and undo [cap:DO-13]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Tasks' }))
    const items = ['paragraph 1', 'paragraph 2', 'paragraph 3']
    await boss.edit(id, [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: ['Review', 'Confirm', 'Confirm', 'Notes'].map((paragraph) => ({ paragraph })),
      },
      { edit: 'setList', paragraphs: items, list: { numbers: '1.1.1' } },
      { edit: 'setList', paragraphs: items.slice(1), level: 2 },
      { edit: 'setList', paragraphs: ['paragraph 2'], checked: false },
      { edit: 'setList', paragraphs: ['paragraph 3'], checked: false },
    ])
    const agent = await agentOf(boss)
    const object = Schema.Struct({
      objects: Schema.Tuple([
        Schema.Struct({
          id: Schema.String,
          task: Schema.optional(Schema.Struct({ checked: Schema.Boolean, label: Schema.String })),
        }),
      ]),
    })
    async function read(place: string) {
      return Schema.decodeUnknownSync(object)(await agent.read(id, { what: 'object', place })).objects[0]
    }
    const parent = await read('paragraph 1'),
      first = await read('paragraph 2'),
      second = await read('paragraph 3')
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 })
    const tasks = await show(page)
    const current = tasks.getByRole('button', { name: 'Make a task' })
    expect(await current.count()).toBe(1)
    await current.click()
    await until(async () => (await read(parent.id)).task, { checked: false, label: 'Review' })
    const left = tasks.getByRole('checkbox', { name: '1.1 Confirm', exact: true })
    const right = tasks.getByRole('checkbox', { name: '1.2 Confirm', exact: true })
    await right.check()
    await until(async () => (await read(second.id)).task, { checked: true, label: 'Confirm' })
    expect(await left.isChecked()).toBe(false)
    const move = await agent.edit(id, [{ edit: 'moveBlocks', blocks: [parent.id, first.id, second.id], where: 'end' }])
    expect(await read('paragraph 4')).toEqual({ id: second.id, task: { checked: true, label: 'Confirm' } })
    await until(() => right.isChecked(), true)
    expect(await left.isChecked()).toBe(false)
    await agent.do('undo', { of: [idIn(move, 'change')] })
    expect(await read('paragraph 3')).toEqual({ id: second.id, task: { checked: true, label: 'Confirm' } })
    expect(await read(first.id)).toEqual(first)
    await page.reload()
    const reopened = await show(page)
    expect(await reopened.getByRole('checkbox', { name: '1.2 Confirm', exact: true }).isChecked()).toBe(true)
    expect(await reopened.getByRole('checkbox', { name: '1.1 Confirm', exact: true }).isChecked()).toBe(false)
  } finally {
    await site.close()
  }
}, 180_000)
