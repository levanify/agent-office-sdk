import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { idIn, listIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('U02 A09 disables locked Board parent choices through ancestors and restores them after explicit unlock [cap:BO-06] [cap:CMD-BOARD-LOCK-FRAME]', async () => {
  const current = await ownList()
  const announced = Object.fromEntries(
    ['addFrame', 'lockFrame', 'moveFrame', 'reparentFrame'].map((name) => ['edit board ' + name, '2026-12-21']),
  )
  const site = await Site.open({
    boardFrames: true,
    announced: { ...current, announced: { ...current.announced, ...announced } },
  })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'board', title: 'Planning', in: shared }))
    const root = { edit: 'addFrame', x: 0, y: 0, width: 320, height: 240, label: 'Group', clip: true }
    await boss.edit(id, [
      root,
      { ...root, x: 80, y: 40, width: 160, height: 100, label: 'Section' },
      { ...root, x: 400, label: 'Independent' },
    ])
    const [a, b, c] = listIn(await boss.read(id, { what: 'object' }), 'objects', z.object({ id: z.string() }))
    if (!a || !b || !c) throw Error('Missing frames')
    await boss.edit(id, [
      { edit: 'reparentFrame', id: b.id, parent: a.id },
      { edit: 'lockFrame', id: a.id, locked: true },
    ])
    const { page, problems } = await site.as(boss, '/files/' + id + '?place=' + c.id, { width: 1440, height: 900 })
    const label = (name: string) => page.getByLabel(name, { exact: true })
    const choose = label('Choose a frame')
    const blocked = async () =>
      Promise.all(
        ['Group', 'Section'].map((name) =>
          label('Parent frame').getByRole('option', { name, exact: true }).isDisabled(),
        ),
      )
    await until(() => choose.inputValue(), c.id)
    expect(await blocked()).toEqual([true, true])
    await choose.selectOption(b.id)
    expect(await label('Frame X').isEnabled()).toBe(false)
    expect(await label('Parent frame').isEnabled()).toBe(false)
    await choose.selectOption(a.id)
    const click = async (name: string) => page.getByRole('button', { name, exact: true }).click()
    await click('Unlock frame')
    const revision = async () => (await boss.read(id))['revision']
    await until(revision, 3)
    await choose.selectOption(c.id)
    await until(blocked, [false, false])
    await click('Undo')
    await until(blocked, [true, true])
    await click('Redo')
    await until(blocked, [false, false])
    await label('Parent frame').selectOption(b.id)
    await until(revision, 6)
    expect(problems.filter((problem) => !problem.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
