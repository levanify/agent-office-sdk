import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Page } from 'playwright-core'
import { agentOf, whomOf, good, idIn, joins, type Caller } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const rows = (page: Page): Promise<readonly string[]> => page.locator('.ao-rows .ao-row-name').allInnerTexts()
const hides = (page: Page, isHidden: boolean): Promise<void> =>
  page.evaluate((hidden) => {
    Object.defineProperty(document, 'visibilityState', {
      configurable: true,
      get: () => (hidden ? 'hidden' : 'visible'),
    })
    document.dispatchEvent(new Event('visibilitychange'))
  }, isHidden)

describe('a list of files while others work', () => {
  let site: Site, boss: Caller, ben: Caller, agent: Caller, shared: string, mine: string
  beforeAll(async () => {
    site = await Site.open()
    const acme = await site.found()
    boss = acme.boss
    shared = acme.shared
    ben = await joins(site.office, acme, 'ben', 'editor')
    agent = await agentOf(boss)
    mine = good(await site.office.settings.me(boss.key)).myFiles
  }, 240_000)
  afterAll(async () => {
    await site.close()
  })
  const makes = async (who: Caller, type: string, title: string, into: string): Promise<string> =>
    idIn(await who.do('create', { type, title, in: into }))

  it('G07 shows what an agent makes in "My files" while a person looks at it, also in the tree beside it', async () => {
    const { page, context, problems } = await site.as(boss)
    await page.getByText('Nothing in here yet').waitFor()
    const folder = await makes(agent, 'folder', 'Deal', mine),
      file = await makes(agent, 'spreadsheet', 'Model', mine)
    await until(() => rows(page), ['Deal', 'Model'], 4)
    await page.getByRole('button', { name: 'Open My files' }).click()
    await page.locator('.ao-tree').getByRole('button', { name: 'Deal', exact: true }).waitFor()
    await agent.edit(file, [{ edit: 'rename', title: 'Model, checked' }])
    await until(() => rows(page), ['Deal', 'Model, checked'], 4)
    await agent.edit(mine, [{ edit: 'moveItems', ids: [file], in: folder }])
    await until(() => rows(page), ['Deal'], 4)
    await page.locator('.ao-rows').getByText('Deal').dblclick()
    await until(() => rows(page), ['Model, checked'], 4)
    await agent.edit(mine, [{ edit: 'renameFolder', id: folder, name: 'Deal 2' }])
    await page.getByRole('heading', { name: 'Deal 2' }).waitFor()
    expect(problems).toEqual([])
    await context.close()
  })
  it('G07 keeps what is chosen and where the list stands when another person adds and removes files', async () => {
    for (let n = 10; n < 50; n++) await makes(boss, 'folder', `Folder ${n}`, shared)
    const { page, context } = await site.as(boss, `/folders/${shared}`)
    await page.getByText('Folder 49').first().waitFor()
    await page.locator('.ao-rows').getByRole('checkbox').nth(30).check()
    const inside = page.locator('.ao-rows').getByText('Folder 40')
    await inside.scrollIntoViewIfNeeded()
    const before = await inside.boundingBox(),
      seen = await page.evaluate(() => {
        const list = document.querySelector('.ao-rows'),
          changes = { waiting: 0 }
        new MutationObserver(() => {
          if (document.querySelector('.ao-waiting') !== null) changes.waiting++
        }).observe(list?.parentElement ?? document.body, { childList: true, subtree: true })
        Object.assign(window, { changes })
        return list?.childElementCount
      })
    expect(seen).toBe(40)
    await makes(ben, 'spreadsheet', 'From Ben', shared)
    await page.getByText('From Ben').waitFor()
    expect(await page.getByText('1 chosen').isVisible()).toBe(true)
    expect(await inside.boundingBox()).toEqual(before)
    expect(
      await page.evaluate(() => JSON.stringify(Object.entries(window).find(([name]) => name === 'changes')?.[1])),
    ).toBe('{"waiting":0}')
    await context.close()
  })
  it('G07 refreshes the bin, what is shared with a person, and a search that is open', async () => {
    const mineOnly = await makes(boss, 'spreadsheet', 'Quarter one', mine),
      benSees = await site.as(ben, '/shared'),
      bossSees = await site.as(boss, '/bin'),
      searching = await site.as(boss, '/search?for=Quarter')
    await benSees.page.getByText('Nothing here yet').waitFor()
    await bossSees.page.getByText('The bin is empty').waitFor()
    await searching.page.getByText('Quarter one').waitFor()
    good(
      await boss.approve(
        await boss.send('share', {
          id: mineOnly,
          change: { kind: 'give', to: whomOf(site.acme, 'ben'), role: 'viewer' },
          changeId: boss.changeId(),
        }),
      ),
    )
    await benSees.page.getByText('Quarter one').waitFor()
    await makes(agent, 'document', 'Quarter two', mine)
    await searching.page.getByText('Quarter two').waitFor()
    good(await boss.approve(await boss.send('delete', { id: mineOnly, changeId: boss.changeId() })))
    await bossSees.page.getByText('Quarter one').waitFor()
    await benSees.page.getByText('Nothing here yet').waitFor()
    await until(() => searching.page.locator('.ao-found-file').allInnerTexts(), ['Quarter two'])
    expect(await bossSees.page.locator('.ao-rows').innerText()).toContain('Quarter one')
    for (const { context } of [benSees, bossSees, searching]) await context.close()
  })
  it('U04 shows when each file last changed and who did it, sorts by it, and leads to a decision that waits', async () => {
    const folder = await makes(boss, 'folder', 'Newest', shared),
      old = await makes(boss, 'spreadsheet', 'A budget', folder),
      plan = await makes(ben, 'spreadsheet', 'B plan', folder),
      typed = (text: string) => [{ edit: 'setCells', at: 'Sheet1!A1', values: [[text]] }]
    await site.database.ask(`update artifact set changed_at = now() - interval '12 minutes' where id = $1`, [old])
    await agent.edit(plan, typed('from the agent'))
    const { page, context } = await site.as(boss, `/folders/${folder}`),
      lines = (): Promise<readonly string[]> =>
        page
          .locator('.ao-rows li')
          .evaluateAll((all) =>
            all.map((one) =>
              [...one.querySelectorAll('.ao-row-name, time, time + span')]
                .map((part) => part.textContent.replace(/1[123] min/, '12 min'))
                .join(' | '),
            ),
          )
    await until(lines, ['A budget | 12 min ago | boss', 'B plan | just now | Claude, for boss'])
    await page.getByRole('button', { name: 'Last changed' }).click()
    await until(() => rows(page), ['B plan', 'A budget'])
    const draft = idIn(await agent.edit(old, typed('in the draft'), { draft: 'new' }), 'draft')
    await ben.edit(old, typed('from Ben'))
    await boss.do('merge', { id: old, draft, baseRevision: 1 })
    await page.reload()
    await page.getByRole('button', { name: 'Needs a decision' }).click()
    await page.getByText('from Ben').first().waitFor()
    expect(page.url()).toContain(draft)
    await context.close()
  })
  it('U08 R07 asks again when the connection is back, and when a page that rested is looked at again', async () => {
    const { page, context } = await site.window()
    await context.addCookies(boss.cookies(site.address))
    const lines = { open: 0 }
    page.on('websocket', (line) => {
      lines.open++
      line.on('close', () => {
        lines.open--
      })
    })
    await page.goto(`${site.address}/folders/${shared}`)
    await page.getByText('Folder 49').first().waitFor()
    await until(() => Promise.resolve(lines.open), 1)
    await hides(page, true)
    await until(() => Promise.resolve(lines.open), 0)
    await makes(ben, 'document', 'While hidden', shared)
    expect(await page.getByText('While hidden').count()).toBe(0)
    await hides(page, false)
    await page.getByText('While hidden').waitFor()
    await site.stop()
    await until(() => Promise.resolve(lines.open), 0)
    await site.start()
    await makes(ben.on(site.office), 'document', 'After a restart', shared)
    await page.getByText('After a restart').waitFor()
    await context.close()
  })
})
