import { expect, it } from 'vitest'
import { textsOf } from '../server/changed-in-office.ts'
import { idIn, type Caller } from '../server/test-office.ts'
import { Site } from './site.ts'

const opening = 'Revenue grew strongly across every region this year.',
  costs = 'Costs stayed below the annual budget.',
  now = 'Costs stayed below the quarterly budget.'

it('U10 W01 compares a document with another one and opens the result with tracked changes [cap:DO-61]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found(),
      plan = async (who: Caller, title: string, texts: readonly string[]): Promise<string> => {
        const id = idIn(await who.do('create', { type: 'document', title, in: shared }))
        await who.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: texts.map((paragraph) => ({ paragraph })) }])
        return id
      },
      left = await plan(boss, 'First plan', [opening, costs])
    await plan(boss, 'Second plan', [opening, now])
    const { page, context, problems } = await site.as(boss, `/files/${left}`, { width: 1360, height: 880 })
    await page.getByRole('button', { name: 'History', exact: true }).click()
    await page.getByRole('complementary', { name: 'History' }).waitFor()
    const start = page.getByRole('button', { name: 'Compare with another document', exact: true })
    await expect.poll(() => start.count(), { timeout: 20_000 }).toBe(1)
    await start.click()
    const dialog = page.getByRole('dialog', { name: 'Compare "First plan" with' })
    await dialog.getByRole('button', { name: 'Shared' }).click()
    await dialog.getByRole('button', { name: 'Second plan' }).waitFor()
    expect(await dialog.getByRole('button', { name: 'First plan' }).count()).toBe(0)
    await dialog.getByRole('button', { name: 'Second plan' }).click()
    await page.waitForURL((url) => url.pathname.startsWith('/files/a_') && !url.pathname.endsWith(left))
    const made = new URL(page.url()).pathname.split('/').at(-1) ?? ''
    await boss.edit(made, [{ edit: 'reviewChanges', changes: 'all', accept: false }])
    expect(await textsOf(boss, made)).toEqual([opening, costs])
    expect(problems).toEqual([])
    await context.close()
  } finally {
    await site.close()
  }
}, 240_000)
