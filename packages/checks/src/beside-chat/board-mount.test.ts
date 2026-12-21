import { expect, it } from 'vitest'
import { ownList } from '@office/server'
import { Caller, idIn } from '../server/test-office.ts'
import { builtPage } from './built-pages.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('U07 keeps two embedded Board cameras and selections independent with only frame creation announced [cap:WORK-K3] [cap:WORK-K2] [cap:BO-01]', async () => {
  const current = await ownList()
  const site = await Site.open({
    boardFrames: true,
    announced: { ...current, announced: { ...current.announced, 'edit board addFrame': '2026-12-21' } },
  })
  try {
    await site.found()
    const address = await site.chat(await builtPage('chat-while-developing'))
    const user = new Caller(site.office, await (await fetch(address + '/office-token', { method: 'POST' })).text())
    const id = idIn(await user.do('create', { type: 'board', title: 'Planning' }))
    await user.edit(id, [{ edit: 'addFrame', x: 0, y: 0, width: 180, height: 90, label: 'Home', clip: true }])
    await user.do('create', { type: 'spreadsheet', title: 'Budget' })
    const { page, problems } = await site.window()
    await page.addInitScript({
      content:
        "document.addEventListener('readystatechange', () => { const place = document.querySelector('.page'); if (document.readyState === 'interactive') place.after(place.cloneNode()) })",
    })
    await page.goto(address)
    const pages = page.locator('.page')
    const first = pages.nth(0),
      second = pages.nth(1)
    for (const panel of [first, second]) {
      await panel.getByRole('button', { name: 'Budget', exact: true }).waitFor()
      const opening = panel.getByRole('button', { name: 'Planning', exact: true })
      expect(await opening.count()).toBe(1)
      await opening.click()
      await panel.getByRole('region', { name: 'Board canvas' }).waitFor()
      expect(await panel.getByLabel('Frame X', { exact: true }).isDisabled()).toBe(true)
      expect(await panel.getByLabel('Frame label', { exact: true }).isDisabled()).toBe(true)
      expect(await panel.getByLabel('Parent frame', { exact: true }).isDisabled()).toBe(true)
      expect(await panel.getByRole('button', { name: 'Lock frame', exact: true }).count()).toBe(0)
    }
    await first.getByRole('button', { name: 'Zoom in', exact: true }).click()
    await first.getByRole('button', { name: 'Add frame', exact: true }).click()
    await until(() => second.getByRole('button', { name: 'Frame 2', exact: true }).count(), 1)
    expect(await first.getByRole('button', { name: '125%', exact: true }).count()).toBe(1)
    expect(await second.getByRole('button', { name: '100%', exact: true }).count()).toBe(1)
    expect(await first.getByLabel('Frame label', { exact: true }).inputValue()).toBe('Frame 2')
    expect(await second.getByLabel('Frame label', { exact: true }).inputValue()).toBe('Home')
    expect((await user.read(id))['revision']).toBe(2)
    expect(problems.filter((problem) => !problem.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 240_000)
