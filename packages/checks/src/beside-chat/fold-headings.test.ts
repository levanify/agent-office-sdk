import type { Page } from 'playwright-core'
import { it, expect } from 'vitest'
import { Site } from './site.ts'
import { until } from './hands.ts'
import { joins, idIn, numberIn } from '../server/test-office.ts'

const rows = (page: Page) => page.locator('.ao-outline .ao-jump b').allTextContents()
it('W08 keeps folds private when a viewer follows a duplicate heading through a subtree move [cap:DO-14]', async () => {
  const site = await Site.open()
  try {
    const team = await site.found(),
      viewer = await joins(site.office, team, 'reader', 'viewer')
    const id = idIn(await team.boss.do('create', { type: 'document', title: 'Regions', in: team.shared }))
    const heading = { paragraph: 'Sales', named: 'Heading 1' }
    const start = numberIn(
      await team.boss.edit(id, [
        {
          edit: 'insertBlocks',
          where: 'end',
          blocks: [
            heading,
            { paragraph: 'North', named: 'Heading 3' },
            { paragraph: 'Details', named: 'Heading 4' },
            heading,
            { paragraph: 'South', named: 'Heading 3' },
          ],
        },
      ]),
    )
    const size = { width: 1600, height: 900 },
      at = '/files/' + id
    const { page: one } = await site.as(viewer, at, size),
      { page: two } = await site.as(team.boss, at, size)
    const all = ['Sales', 'North', 'Details', 'Sales', 'South']
    for (const page of [one, two]) {
      await page.getByRole('button', { name: 'Outline', exact: true }).click()
      await until(() => rows(page), all)
    }
    const choose = (says: string) => one.getByRole('button', { name: says, exact: true }).first().click()
    await choose('Collapse North')
    await until(() => rows(one), ['Sales', 'North', 'Sales', 'South'])
    await choose('Collapse Sales')
    await until(() => rows(one), ['Sales', 'Sales', 'South'])
    expect(await rows(two)).toEqual(all)
    expect(numberIn(await team.boss.read(id))).toBe(start)
    expect(await one.getByRole('button', { name: 'Move this part down' }).count()).toBe(0)
    await two.locator('.ao-outline .ao-jump').first().hover()
    await two.getByRole('button', { name: 'Move this part down' }).first().click()
    await until(() => rows(two), ['Sales', 'South', 'Sales', 'North', 'Details'])
    await until(() => rows(one), ['Sales', 'South', 'Sales'])
    await choose('Expand Sales')
    await until(() => rows(one), ['Sales', 'South', 'Sales', 'North'])
    await choose('Expand North')
    await until(() => rows(one), ['Sales', 'South', 'Sales', 'North', 'Details'])
    expect(numberIn(await team.boss.read(id))).toBe(start + 1)
  } finally {
    await site.close()
  }
}, 180_000)
