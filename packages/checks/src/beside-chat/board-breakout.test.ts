import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { emailOf, good, idIn, joins } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'
it('U02 U03 creates two breakout rooms, edits only the assigned frames and returns to the selected main Board frame [cap:BO-36]', async () => {
  const list = await ownList()
  const announced = { ...list.announced, 'edit board addFrame': '2026-12-21', 'edit board renameFrame': '2026-12-21' }
  const site = await Site.open({ boardFrames: true, announced: { ...list, announced } })
  try {
    const team = await site.found(),
      { boss, shared } = team
    const author = await joins(site.office, team, 'editor', 'editor')
    const writer = emailOf(team, 'editor')
    const root = { edit: 'addFrame', label: 'Agenda', width: 240, height: 100, x: 0, y: 0, clip: true }
    const id = idIn(await boss.do('create', { type: 'board', title: 'Team', in: shared }))
    await boss.edit(id, [root, { ...root, label: 'Wrap up', x: 10000 }])
    const create = async (title: string) => {
      const room = good(await site.office.settings.addWorkspace(boss.key, title, 'UTC')).id
      const child = idIn(await boss.do('create', { type: 'board', title, in: room }))
      await boss.edit(child, [
        { ...root, label: title + ' goal' },
        { ...root, label: 'Omit this frame', x: 280 },
      ])
      good(
        await boss.approve(await boss.do('share', { id: room, change: { kind: 'give', to: writer, role: 'editor' } })),
      )
      return child
    }
    const east = await create('East'),
      west = await create('West')
    const host = await site.as(boss, '/files/' + id, { width: 1500, height: 940 })
    const { page, problems } = await site.as(author, '/files/' + id, { width: 1500, height: 940 })
    const button = (name: string) => host.page.getByRole('button', { name, exact: true })
    const press = async (name: string) => page.getByRole('button', { name, exact: true }).click()
    await button('Add frame').waitFor()
    expect(await button('Breakout rooms').count()).toBe(1)
    await button('Breakout rooms').click()
    for (const [room, title] of [
      [east, 'East'],
      [west, 'West'],
    ] as const) {
      await host.page.getByLabel('Room Board ID', { exact: true }).fill(room)
      await button('Find room frames').click()
      await host.page.getByLabel(title + ' goal', { exact: true }).check()
      await host.page.getByLabel('Participants', { exact: true }).fill(writer)
      await button('Add room').click()
    }
    await button('Start rooms').click()
    await button('End rooms').waitFor()
    const chosen = page.getByLabel('Choose a frame', { exact: true })
    await chosen.selectOption({ label: 'Wrap up' })
    const active = await chosen.inputValue()
    expect(active).not.toBe('')
    await press('Breakout rooms')
    await press('Find my rooms')
    await press('Join East')
    const rename = page.getByLabel('Room frame label', { exact: true })
    await until(() => rename.inputValue(), 'East goal')
    expect(await page.getByText('Omit this frame', { exact: true }).count()).toBe(0)
    await rename.fill('New plan')
    await press('Save room frame')
    await until(() => boss.lines(east), ['New plan', 'Omit this frame'])
    await press('Join West')
    await until(() => rename.inputValue(), 'West goal')
    await press('Return to main Board')
    await page.getByRole('button', { name: 'Breakout rooms', exact: true }).waitFor()
    expect(await chosen.inputValue()).toBe(active)
    expect(await boss.lines(id)).toEqual(['Agenda', 'Wrap up'])
    expect(await boss.lines(west)).toEqual(['West goal', 'Omit this frame'])
    await button('End rooms').click()
    await button('Breakout rooms').waitFor()
    expect([...host.problems, ...problems].filter((line) => !line.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
