import { expect, it } from 'vitest'
import { idIn, joins, good } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'
it('D06 expands a shared heading locally for a reader and leaves the saved presentation unchanged [cap:SL-08] [cap:CMD-DECK-SET-SECTION]', async () => {
  const announced = Object.fromEntries(['addSlide', 'setSection'].map((name) => ['edit deck ' + name, '2026-12-20']))
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const team = await site.found(),
      viewer = await joins(site.office, team, 'viewer', 'viewer')
    const id = idIn(await team.boss.do('create', { type: 'deck', title: 'Visible', in: team.shared }))
    good(
      await team.boss.edit(id, [
        { edit: 'addSlide', layout: 'Title Only', title: 'First', where: 'end' },
        { edit: 'addSlide', layout: 'Title Only', title: 'Later', where: 'end' },
        { edit: 'setSection', slides: ['Slide 2'], collapsed: true, name: 'Second' },
      ]),
    )
    const { page } = await site.as(viewer, '/files/' + id)
    const expand = page.getByRole('button', { name: 'Expand Second', exact: true })
    const count = () => page.locator('.ao-strip-slide').count()
    await expand.waitFor({ timeout: 8000 })
    expect(await count()).toBe(1)
    expect(await page.getByRole('button', { name: 'Move Second up' }).count()).toBe(0)
    await expand.click()
    await until(count, 2, 12)
    expect(await team.boss.do('fetch', { id, what: 'outline' })).toHaveProperty('revision', 1)
    await page.reload()
    await expand.waitFor({ timeout: 8000 })
    expect(await count()).toBe(1)
  } finally {
    await site.close()
  }
}, 120000)
