import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { idIn, joins, saying } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('U02 P03 keeps a Board brainstorm private until explicit reveal then shows exactly one batch to a viewer [cap:BO-33]', async () => {
  const list = await ownList(),
    announced = { ...list.announced, 'edit board addFrame': '2026-12-21' }
  const site = await Site.open({ boardFrames: true, announced: { ...list, announced } })
  try {
    const team = await site.found(),
      { boss, shared } = team
    const viewer = await joins(site.office, team, 'reader', 'viewer')
    const id = idIn(await boss.do('create', { type: 'board', title: 'Ideas', in: shared }))
    const { page, problems } = await site.as(boss, '/files/' + id, { width: 1500, height: 940 })
    const remote = await site.as(viewer, '/files/' + id)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    await button('Add frame').waitFor()
    expect(await button('Private brainstorm').count()).toBe(1)
    expect(await remote.page.getByRole('button', { name: 'Private brainstorm' }).count()).toBe(0)
    await button('Private brainstorm').click()
    await button('Start private batch').click()
    const idea = page.getByLabel('Private note', { exact: true })
    for (const note of ['Review metrics', 'Plan a test']) {
      await idea.fill(note)
      await button('Keep private').click()
      await page.getByText(note, { exact: true }).waitFor()
    }
    expect(await viewer.lines(id)).toEqual([])
    expect(await remote.page.getByRole('button', { name: 'Review metrics', exact: true }).count()).toBe(0)
    await button('Undo private note').click()
    await until(() => page.getByText('Plan a test', { exact: true }).count(), 0)
    await button('Redo private note').click()
    await page.getByText('Plan a test', { exact: true }).waitFor()
    expect(await button('Reveal on Board').isDisabled()).toBe(true)
    await page.getByLabel('Share with everyone who can read this Board', { exact: true }).check()
    await button('Reveal on Board').click()
    await until(() => viewer.lines(id), ['Review metrics', 'Plan a test'])
    expect((await viewer.read(id))['revision']).toBe(1)
    await remote.page.getByRole('button', { name: 'Review metrics', exact: true }).waitFor()
    expect((await boss.read(id, { what: 'history' }))['changes']).toMatchObject([
      { revision: 1, says: saying('everyone who can read') },
    ])
    expect([...problems, ...remote.problems].filter((line) => !line.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
