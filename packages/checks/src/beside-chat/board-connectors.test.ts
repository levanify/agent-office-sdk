import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { idIn, joins, listIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('U02 A02 draws a labeled Board connector, reroutes, reconnects and reopens it for a viewer [cap:BO-12]', async () => {
  const current = await ownList()
  const names = ['addFrame', 'moveFrame', 'connectFrames', 'reconnectFrames']
  const edits = Object.fromEntries(names.map((name) => ['edit board ' + name, '2026-12-21']))
  const site = await Site.open({
    boardFrames: true,
    announced: { ...current, announced: { ...current.announced, ...edits } },
  })
  try {
    const team = await site.found(),
      { boss, shared } = team
    const viewer = await joins(site.office, team, 'viewer', 'viewer')
    const id = idIn(await boss.do('create', { type: 'board', title: 'Review', in: shared }))
    const root = { edit: 'addFrame', x: 0, y: 0, width: 60, height: 40, label: 'Source', clip: false }
    await boss.edit(id, [root, { ...root, x: 250, label: 'Target' }, { ...root, x: 160, y: 115, label: 'Other' }])
    const inspect = async () =>
      listIn(
        await viewer.read(id, { what: 'object' }),
        'objects',
        z.object({ id: z.string(), edge: z.object({ to: z.object({ id: z.string() }) }).optional() }),
      )
    const [source, target, other] = await inspect()
    if (!source || !target || !other) throw Error('Missing frames')
    const { page, problems } = await site.as(boss, '/files/' + id, { width: 1480, height: 1010 })
    const label = (name: string) => page.getByLabel(name, { exact: true })
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const revision = (n: number) => until(async () => (await viewer.read(id))['revision'], n)
    await button('Add frame').waitFor()
    expect(await button('Connect frames').count()).toBe(1)
    await label('Connector from').selectOption(source.id)
    await label('Connector to').selectOption(target.id)
    await label('Connector label').fill('Review')
    await button('Connect frames').click()
    await revision(2)
    const arrow = (await inspect()).at(-1)
    if (!arrow?.edge) throw Error('Missing edge')
    expect(arrow.edge.to.id).toBe(target.id)
    const drawn = page.getByRole('img', { name: 'Review', exact: true })
    const line = drawn.locator('path').first()
    expect(await drawn.locator('path').count()).toBeGreaterThan(1)
    expect(await drawn.locator('text').textContent()).toBe('Review')
    const path = await line.getAttribute('d')
    await label('Choose a frame').selectOption(target.id)
    await label('Frame Y').fill('55')
    await button('Apply frame').click()
    await revision(3)
    const moved = await line.getAttribute('d')
    expect(moved).not.toBe(path)
    await label('Choose a connector').selectOption(arrow.id)
    await label('Connector to').selectOption(other.id)
    await button('Reconnect frames').click()
    await revision(4)
    const replacement = await line.getAttribute('d')
    expect(replacement).not.toBe(moved)
    expect((await inspect()).at(-1)).toMatchObject({ id: arrow.id, edge: { to: { id: other.id } } })
    await button('Undo').click()
    await revision(5)
    expect(await line.getAttribute('d')).toBe(moved)
    await button('Redo').click()
    await revision(6)
    await page.reload()
    await drawn.waitFor()
    expect(await line.getAttribute('d')).toBe(replacement)
    const reading = await site.as(viewer, '/files/' + id + '?place=' + arrow.id)
    await reading.page.getByRole('img', { name: 'Review', exact: true }).waitFor()
    expect(await reading.page.getByLabel('Connector from', { exact: true }).count()).toBe(0)
    expect([...problems, ...reading.problems].filter((error) => !error.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
