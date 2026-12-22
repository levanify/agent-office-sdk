import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { idIn, listIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('U02 A07 publishes a private Board template, reloads it and opens an editable copy in a new tab [cap:BO-07] [cap:BO-07-EXT]', async () => {
  const current = await ownList()
  const announced = Object.fromEntries(['addFrame', 'renameFrame'].map((name) => ['edit board ' + name, '2026-12-21']))
  const site = await Site.open({
    boardFrames: true,
    announced: { ...current, announced: { ...current.announced, ...announced } },
  })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'board', title: 'Planning', in: shared }))
    await boss.edit(id, [{ edit: 'addFrame', x: 0, y: 0, width: 320, height: 240, label: 'Goal', clip: true }])
    const { page, problems } = await site.as(boss, '/files/' + id, { width: 1440, height: 900 })
    const label = (name: string) => page.getByLabel(name, { exact: true })
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const lookup = async (query: string) =>
      listIn(await boss.do('search', { query, type: 'board' }), 'results', z.object({ id: z.string() }))
    const original = await page.getByRole('combobox', { name: 'Choose a frame', exact: true }).inputValue()
    expect(await button('Save template').count()).toBe(1)
    await button('Save template').click()
    await label('Template name').fill('Monthly')
    await label('Template tags').fill(' Planning, northstar ')
    await button('Save privately').click()
    await until(() => button('Use template').count(), 1)
    expect(await button('Add frame').count()).toBe(0)
    const template = await page.getByRole('combobox', { name: 'Choose a frame', exact: true }).inputValue()
    expect(template).not.toEqual(original)
    const [entry] = await lookup('NORTHSTAR')
    if (!entry) throw Error('Missing saved template')
    await page.reload()
    await until(() => button('Use template').count(), 1)
    expect(await page.getByRole('combobox', { name: 'Choose a frame', exact: true }).inputValue()).toBe(template)
    await button('Use template').click()
    await label('Board name').fill('September')
    await button('Create Board').click()
    await until(() => button('Add frame').count(), 1)
    const copy = await page.getByRole('combobox', { name: 'Choose a frame', exact: true }).inputValue()
    expect([template, original]).not.toContain(copy)
    const [result] = await lookup('September')
    if (!result) throw Error('Missing new Board')
    await button('Add frame').click()
    await until(async () => (await boss.read(result.id))['revision'], 1)
    expect((await boss.read(entry.id))['revision']).toBe(0)
    expect((await boss.read(id))['revision']).toBe(1)
    expect(problems.filter((problem) => !problem.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
