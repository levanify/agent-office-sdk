import { expect, it } from 'vitest'
import { z } from 'zod'
import { ownList } from '@office/server'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn, joins, listIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const object = z.object({
  id: z.string(),
  text: z.string(),
  frame: z.object({ x: z.number(), y: z.number(), parent: z.string().nullable(), locked: z.boolean() }),
})
const setup = async () => {
  const current = await ownList()
  const names = ['addFrame', 'lockFrame', 'moveFrame', 'renameFrame', 'reparentFrame']
  const edits = Object.fromEntries(names.map((name) => ['edit board ' + name, '2026-12-21']))
  return Site.open({ boardFrames: true, announced: { ...current, announced: { ...current.announced, ...edits } } })
}

it('U02 U03 pans a Board between distant objects and keeps children aligned after live motion and undo [cap:WORK-K2] [cap:BO-01] [cap:BO-02]', async () => {
  const site = await setup()
  try {
    const company = await site.found(),
      { boss, shared } = company
    const agent = overMcp(await agentOf(boss), site.address)
    const id = idIn(await agent.do('create', { type: 'board', title: 'Layout', in: shared }))
    const root = { edit: 'addFrame', label: 'Root', x: 0, y: 0, width: 260, height: 130, clip: true }
    await agent.edit(id, [
      root,
      { ...root, x: 40, y: 40, width: 90, height: 45, label: 'Notes' },
      { ...root, x: 1e12, label: 'Far' },
    ])
    const inspect = async () => listIn(await agent.read(id, { what: 'object' }), 'objects', object)
    const before = await inspect()
    const parent = before.find((item) => item.text === 'Root')?.id,
      child = before.find((item) => item.text === 'Notes')?.id,
      far = before.find((item) => item.text === 'Far')?.id
    if (parent === undefined || child === undefined || far === undefined) throw new Error('Missing frames')
    const { page, problems } = await site.as(boss, '/files/' + id + '?place=' + child)
    const canvas = page.getByRole('region', { name: 'Board canvas' })
    await canvas.or(page.getByText('This file cannot be opened')).first().waitFor()
    expect(await canvas.count()).toBe(1)
    const choose = page.getByLabel('Choose a frame', { exact: true })
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    await until(() => choose.inputValue(), child)
    await choose.selectOption(far)
    expect(await canvas.getByRole('button', { name: 'Far' }).count()).toBe(1)
    expect(await canvas.getByRole('button', { name: 'Root' }).count()).toBe(0)
    const x = page.getByLabel('Frame X', { exact: true })
    expect(await x.inputValue()).toBe('1000000000000')
    await button('Zoom in').click()
    await button('Pan left').click()
    expect(await x.inputValue()).toBe('1000000000000')
    expect(await inspect()).toEqual(before)
    expect((await agent.read(id))['revision']).toBe(1)
    await choose.selectOption(child)
    await page.getByLabel('Parent frame', { exact: true }).selectOption(parent)
    await until(async () => (await inspect()).find((item) => item.id === child)?.frame, {
      parent,
      x: 40,
      y: 40,
      locked: false,
    })
    await choose.selectOption(parent)
    await x.fill('120')
    await button('Apply frame').click()
    await until(async () => (await inspect()).find((item) => item.id === child)?.frame.x, 160)
    await button('Undo').click()
    await until(async () => (await inspect()).find((item) => item.id === child)?.frame.x, 40)
    await button('Redo').click()
    await until(async () => (await inspect()).find((item) => item.id === child)?.frame.x, 160)
    await button('Lock frame').click()
    await until(async () => (await inspect()).find((item) => item.id === parent)?.frame.locked, true)
    await choose.selectOption(child)
    expect(await x.isDisabled()).toBe(true)
    await agent.edit(id, [
      { edit: 'lockFrame', id: parent, locked: false },
      { edit: 'moveFrame', id: parent, x: -20, y: 10 },
    ])
    await until(() => x.inputValue(), '20')
    expect(await x.isEnabled()).toBe(true)
    const viewer = await joins(site.office, company, 'boardreader', 'viewer')
    const reading = await site.as(viewer, '/files/' + id + '?place=' + child)
    await reading.page.getByRole('region', { name: 'Board canvas' }).waitFor()
    await reading.page.getByRole('button', { name: 'Zoom out', exact: true }).click()
    expect(await reading.page.getByLabel('Frame X', { exact: true }).isDisabled()).toBe(true)
    expect(await reading.page.getByRole('button', { name: 'Add frame', exact: true }).count()).toBe(0)
    expect(await page.getByRole('button', { name: /Download|Comments/ }).count()).toBe(0)
    expect([...problems, ...reading.problems].filter((problem) => !problem.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)

it('U01 creates a Board and labels a frame only when the host advertises authoring [cap:WORK-K2] [cap:BO-02]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const { page } = await site.as(boss, '/folders/' + shared)
    await page.getByRole('button', { name: 'New', exact: true }).first().click()
    await page.getByRole('menuitem', { name: 'Folder', exact: true }).waitFor()
    expect(await page.getByRole('menuitem', { name: 'Board', exact: true }).count()).toBe(0)
  } finally {
    await site.close()
  }
  const boards = await setup()
  try {
    const { boss, shared } = await boards.found()
    const { page } = await boards.as(boss, '/folders/' + shared)
    await page.getByRole('button', { name: 'New', exact: true }).first().click()
    const entry = page.getByRole('menuitem', { name: 'Board', exact: true })
    await until(() => entry.count(), 1, 10)
    await entry.click()
    const dialog = page.getByRole('dialog')
    await dialog.getByLabel('Name', { exact: true }).fill('Planning')
    await dialog.getByRole('button', { name: 'Create', exact: true }).click()
    await page.getByRole('button', { name: 'Add frame', exact: true }).click()
    await page.getByLabel('Frame label', { exact: true }).fill('Delivery')
    await page.getByRole('button', { name: 'Apply frame', exact: true }).click()
    const id = new URL(page.url()).pathname.split('/').at(-1)
    if (id === undefined || id === '') throw new Error('No Board URL')
    await until(
      async () => listIn(await boss.read(id, { what: 'object' }), 'objects', object).map((item) => item.text),
      ['Delivery'],
    )
    await page.reload()
    await page.getByRole('region', { name: 'Board canvas' }).waitFor()
    expect(await page.getByRole('button', { name: 'Delivery', exact: true }).count()).toBe(1)
  } finally {
    await boards.close()
  }
}, 180_000)
