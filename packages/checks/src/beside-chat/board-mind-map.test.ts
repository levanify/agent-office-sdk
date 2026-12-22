import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { idIn, joins, listIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('U02 A02 adds labeled branches and moves a subtree through undo, redo, reopen and read-only view [cap:BO-14]', async () => {
  const current = await ownList()
  const names = ['addFrame', 'moveFrame', 'addBranch', 'moveBranch']
  const edits = Object.fromEntries(names.map((name) => ['edit board ' + name, '2026-12-21']))
  const site = await Site.open({
    boardFrames: true,
    announced: { ...current, announced: { ...current.announced, ...edits } },
  })
  try {
    const team = await site.found(),
      { boss, shared } = team
    const viewer = await joins(site.office, team, 'reader', 'viewer')
    const id = idIn(await boss.do('create', { type: 'board', title: 'Plan', in: shared }))
    await boss.edit(id, [{ edit: 'addFrame', label: 'Plan', x: 0, y: 0, width: 160, height: 60, clip: false }])
    const root = z
      .string()
      .parse(listIn(await viewer.read(id, { what: 'object' }), 'objects', z.object({ id: z.string() }))[0]?.id)
    const node = z.object({
      id: z.string(),
      parent: z.string().nullable(),
      label: z.string(),
      x: z.number(),
      y: z.number(),
    })
    const read = async () =>
      listIn(
        await viewer.read(id, { what: 'object', place: root }),
        'objects',
        z.object({ frame: z.object({ mindMap: z.object({ nodes: z.array(node) }) }) }),
      )[0]?.frame.mindMap.nodes
    const { page, problems } = await site.as(boss, '/files/' + id + '?place=' + root, { width: 1560, height: 1000 })
    const label = (name: string) => page.getByLabel(name, { exact: true })
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const commit = (n: number) => until(async () => (await viewer.read(id))['revision'], n)
    await button('Add frame').waitFor()
    expect(await button('Mind map').count()).toBe(1)
    await button('Mind map').click()
    const add = async (text: string, parent: string, position: number, n: number) => {
      await label('Branch label').fill(text)
      await label('Parent branch').selectOption(parent)
      await label('Branch position').fill(String(position))
      await button('Add branch').click()
      await commit(n)
    }
    await add('Review', '', 0, 2)
    const review = z.string().parse((await read())?.[0]?.id)
    await add('Tax', review, 0, 3)
    await add('Approve', '', 1, 4)
    const before = await read()
    const approval = z.string().parse(before?.[2]?.id)
    const visible = page.getByRole('img', { name: 'Tax', exact: true })
    await visible.waitFor()
    expect(await visible.locator('text').textContent()).toBe('Tax')
    const old = await visible.getAttribute('transform')
    await label('Choose branch').selectOption(review)
    await label('Parent branch').selectOption(approval)
    await label('Branch position').fill('0')
    await button('Move branch').click()
    await commit(5)
    const after = await read()
    expect(after).toMatchObject([
      { id: approval, x: 320 },
      { id: review, parent: approval, x: 560 },
      { parent: review, x: 800 },
    ])
    expect(await visible.getAttribute('transform')).not.toBe(old)
    await button('Undo').click()
    await commit(6)
    expect(await read()).toEqual(before)
    expect(await visible.getAttribute('transform')).toBe(old)
    await button('Redo').click()
    await commit(7)
    await page.reload()
    await page.getByRole('img', { name: 'Review', exact: true }).waitFor()
    expect(await read()).toEqual(after)
    const viewing = await site.as(viewer, '/files/' + id + '?place=' + root)
    await viewing.page.getByRole('img', { name: 'Approve', exact: true }).waitFor()
    expect(await viewing.page.getByRole('button', { name: 'Mind map', exact: true }).count()).toBe(0)
    expect([...problems, ...viewing.problems].filter((e) => !e.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
