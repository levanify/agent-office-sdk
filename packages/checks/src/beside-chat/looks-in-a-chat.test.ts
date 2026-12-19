import { mkdir } from 'node:fs/promises'
import { join } from 'node:path'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { agentOf, type Caller } from '../server/test-office.ts'
import { ChatApp, type Shown } from './chat-app.ts'
import { memo, model, slides } from './chat-files.ts'
import { Site } from './site.ts'

const pictures = process.env['OFFICE_PICTURES'], widths = [360, 600, 900] as const, themes = ['light', 'dark'] as const
interface Fit { readonly isWide: boolean; readonly isTall: boolean; readonly outside: readonly (string | null)[] }
const fits = async ({ view }: Shown): Promise<Fit> => view.locator('html').evaluate((all) => ({ isWide: all.scrollWidth <= innerWidth, isTall: all.scrollHeight <= innerHeight + 1, outside: [...document.querySelectorAll('button:not(.chat-spot), h1')].filter((b) => { const r = b.getBoundingClientRect(); return r.right > innerWidth + 0.5 || r.left < -0.5 }).map((b) => b.textContent) }))
const kinds = [{ kind: 'sheet', place: 'Sheet1!F7', make: model }, { kind: 'deck', place: 'Slide 1/Title 1', make: slides }, { kind: 'document', place: 'paragraph 2', make: memo }] as const

describe('how a file looks inside a chat app', () => {
  let site: Site, boss: Caller, chat: ChatApp
  const ids = new Map<string, string>()
  beforeAll(async () => {
    site = await Site.open()
    boss = (await site.found()).boss
    for (const { kind, make } of kinds) ids.set(kind, await make(boss))
    chat = await ChatApp.connect(site, await agentOf(boss))
    if (pictures !== undefined) await mkdir(pictures, { recursive: true })
  }, 900_000)
  afterAll(async () => { await chat.close(); await site.close() })

  for (const width of widths) for (const theme of themes) it(`T22 fits ${width} points in ${theme} colours, for each kind of file`, async () => {
    for (const { kind, place } of kinds) {
      const shown = await chat.show({ id: ids.get(kind), place }, { size: { width: width + 24, height: 900 }, context: { theme, availableDisplayModes: ['inline', 'fullscreen'] } })
      await shown.firstPicture()
      await expect.poll(() => fits(shown), { timeout: 20_000 }).toEqual({ isWide: true, isTall: true, outside: [] })
      expect(await shown.view.locator('.chat').evaluate((all) => getComputedStyle(all).backgroundColor)).toBe(theme === 'dark' ? 'rgb(27, 30, 36)' : 'rgb(255, 255, 255)')
      expect(await shown.view.locator('.chat').evaluate((all) => all.getBoundingClientRect().height)).toBeLessThan(650)
      if (pictures !== undefined) await shown.page.screenshot({ path: join(pictures, `${kind}-${width}-${theme}.png`) })
      expect(shown.problems).toEqual([])
      await shown.context.close()
    }
  }, 300_000)
})
