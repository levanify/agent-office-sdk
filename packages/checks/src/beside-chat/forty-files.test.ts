import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { CDPSession, Page } from 'playwright-core'
import { idIn, type Caller } from '../server/test-office.ts'
import { saved } from './hands.ts'
import { Site } from './site.ts'

interface Held { readonly nodes: number; readonly listeners: number; readonly megabytes: number }
const kinds = ['spreadsheet', 'deck', 'document'] as const

describe('opening and closing many files', () => {
  let site: Site, boss: Caller, folder: string
  beforeAll(async () => {
    site = await Site.open()
    const acme = await site.found()
    boss = acme.boss
    folder = idIn(await boss.do('create', { type: 'folder', title: 'Many', in: acme.shared }))
    for (const type of kinds) {
      const id = idIn(await boss.do('create', { type, title: `A ${type}`, in: folder }))
      if (type === 'spreadsheet') await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: Array.from({ length: 2000 }, (_, n) => [n, n * 2, `Line ${n}`]) }])
    }
  }, 240_000)
  afterAll(async () => { await site.close() })
  const turn = async (page: Page, times: number): Promise<void> => {
    for (let n = 0; n < times; n++) {
      const title = `A ${kinds[n % kinds.length] ?? ''}`
      await page.getByRole('main').getByRole('button', { name: title, exact: true }).click()
      await saved(page)
      await page.getByRole('button', { name: `Close ${title}` }).click()
      await page.getByRole('heading', { name: 'Many' }).waitFor()
    }
  }
  const held = async (chrome: CDPSession): Promise<Held> => {
    for (let n = 0; n < 3; n++) await chrome.send('HeapProfiler.collectGarbage')
    const { metrics } = await chrome.send('Performance.getMetrics'), of = (name: string): number => metrics.find((one) => one.name === name)?.value ?? 0
    return { nodes: of('Nodes'), listeners: of('JSEventListeners'), megabytes: of('JSHeapUsedSize') / 1e6 }
  }

  it('U01 leaves nothing behind after forty files were opened and closed', async () => {
    const { page, context, problems } = await site.as(boss, `/folders/${folder}`), chrome = await context.newCDPSession(page)
    await chrome.send('Performance.enable')
    await turn(page, 9)
    const before = await held(chrome)
    await turn(page, 40)
    const after = await held(chrome)
    process.stderr.write(JSON.stringify([before, after]))
    expect(after.nodes - before.nodes).toBeLessThan(200)
    expect(after.listeners - before.listeners).toBeLessThan(40)
    expect(after.megabytes - before.megabytes).toBeLessThan(4)
    expect(problems).toEqual([])
    await context.close()
  }, 240_000)
})
