import { scheduler } from 'node:timers/promises'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn, type Caller } from '../server/test-office.ts'
import { ChatApp, said, styled, type Shown } from './chat-app.ts'
import { model, slides } from './chat-files.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const hostile = '<img src=x onerror="document.title=1"><script>document.title=2</script>]]>&"\'',
  box = (shown: Shown): Promise<number> =>
    shown.page.locator('#outer').evaluate((frame) => Math.round(frame.getBoundingClientRect().height))
const colour = (shown: Shown, of: 'color' | 'backgroundColor'): Promise<string> =>
  shown.view.locator('.chat').evaluate((all, name) => getComputedStyle(all)[name], of)

describe('a file shown inside a chat app', () => {
  let site: Site, boss: Caller, agent: Caller, chat: ChatApp, sheet: string
  beforeAll(async () => {
    site = await Site.open()
    boss = (await site.found()).boss
    agent = await agentOf(boss)
    sheet = await model(boss)
    chat = await ChatApp.connect(site, agent)
  }, 900_000)
  afterAll(async () => {
    await chat.close()
    await site.close()
  })

  it('T22 is one page that loads nothing, under the strictest rules of the standard', async () => {
    expect(chat.html.length).toBeLessThan(450_000)
    expect(chat.html).not.toMatch(/<(script|link|img)[^>]+(src|href)=/)
    const shown = await chat.show({ id: sheet })
    await shown.firstPicture()
    expect(shown.asked).toEqual([])
    expect(shown.problems).toEqual([])
    await expect(
      shown.view.locator('html').evaluate(async () => (await fetch('https://example.com/')).status),
    ).rejects.toThrow()
    await shown.context.close()
  })
  it('T22 follows the colours, the letters and the size of the chat app, also while it is open', async () => {
    const shown = await chat.show(
      { id: sheet },
      { context: { theme: 'dark', containerDimensions: { maxWidth: 900, maxHeight: 4_000 } } },
    )
    await shown.firstPicture()
    expect(await colour(shown, 'backgroundColor')).toBe('rgb(27, 30, 36)')
    await until(async () => (await box(shown)) > 300, true)
    await shown.bridge.sendHostContextChange({
      theme: 'light',
      safeAreaInsets: { top: 11, right: 0, bottom: 0, left: 0 },
      styles: styled({ '--color-text-primary': 'rgb(1, 2, 3)', '--font-sans': 'Georgia, serif' }),
    })
    await until(() => colour(shown, 'backgroundColor'), 'rgb(255, 255, 255)')
    expect(await colour(shown, 'color')).toBe('rgb(1, 2, 3)')
    expect(
      await shown.view
        .locator('.chat')
        .evaluate((all) => `${getComputedStyle(all).fontFamily} ${getComputedStyle(all).paddingTop}`),
    ).toBe('Georgia, serif 11px')
    await shown.context.close()
  })
  it('T22 stays inside a small fixed place and scrolls there', async () => {
    const shown = await chat.show(
      { id: sheet },
      {
        size: { width: 364, height: 700 },
        context: { theme: 'light', containerDimensions: { width: 340, height: 300 } },
      },
    )
    await shown.firstPicture()
    expect(await box(shown)).toBe(300)
    expect(
      await shown.view
        .locator('[data-scrolls]')
        .evaluate((part) => part.scrollHeight > part.clientHeight && part.clientHeight > 60),
    ).toBe(true)
    expect(
      await shown.view
        .locator('html')
        .evaluate((all) => all.scrollHeight <= innerHeight && all.scrollWidth <= innerWidth),
    ).toBe(true)
    await shown.context.close()
  })
  it('T22 loses only the part that a chat app does not support, and gives the address instead', async () => {
    const none = await chat.show({ id: sheet }, { can: {} })
    await none.view.getByText('This chat app cannot show files here').waitFor()
    await none.view.getByText(`${site.address}/files/${sheet}`).waitFor()
    expect(await none.view.getByRole('button').count()).toBe(0)
    await none.context.close()
    const some = await chat.show({ id: sheet }, { can: { serverTools: {} } })
    await some.firstPicture()
    await some.view.getByText(`${site.address}/files/${sheet}`).waitFor()
    await some.view.getByRole('gridcell', { name: /^F6 / }).click()
    expect(await some.view.getByRole('button', { name: /Open in Agent Office|Ask about|Full screen/ }).count()).toBe(0)
    expect(await some.view.getByRole('button', { name: 'Change' }).count()).toBe(1)
    await some.context.close()
  })
  it('T22 says so when the person stopped it', async () => {
    const shown = await chat.show({ id: sheet }, { cancelled: 'You stopped this' })
    await shown.view.getByText('You stopped this').waitFor()
    expect(shown.calls).toEqual([])
    await shown.context.close()
  })
  it('T22 waits for a chat app that begins late, and says when one never answers', async () => {
    const late = await chat.show({ id: sheet }, { greets: () => scheduler.wait(4_000) })
    await late.view.getByText('Opening the file').waitFor()
    await late.firstPicture()
    await late.context.close()
    const never = await chat.show({ id: sheet }, { answers: () => new Promise(() => undefined) })
    await never.view.getByText('The file cannot be reached just now').waitFor({ timeout: 70_000 })
    expect(await never.view.getByRole('button', { name: 'Try again' }).count()).toBe(1)
    await never.context.close()
  }, 120_000)
  it('T22 makes nothing of a file into markup, a link or a program', async () => {
    const id = await model(boss, hostile, undefined, [{ edit: 'setCells', at: 'Sheet1!B6', values: [[hostile]] }]),
      deck = await slides(boss, hostile)
    await boss.edit(id, [{ edit: 'renameSheet', sheet: 'Sheet1', name: '<b>javascript' }])
    await boss.edit(deck, [{ edit: 'setText', at: 'Slide 1/Title 1', text: hostile }])
    for (const file of [id, deck]) {
      const shown = await chat.show({ id: file })
      await shown.firstPicture()
      await shown.view.getByText('onerror').first().waitFor()
      expect(
        await shown.view
          .locator('html')
          .evaluate(() => [
            document.title,
            document.querySelectorAll('script').length,
            document.querySelectorAll('a, iframe, object, embed').length,
            [...document.images].every((i) => i.src.startsWith('data:image/svg+xml;base64,')),
          ]),
      ).toEqual(['Agent Office', 1, 0, true])
      expect([shown.asked, shown.problems]).toEqual([[], []])
      await shown.context.close()
    }
    const shown = await chat.show({ id })
    await shown.firstPicture()
    await shown.view.getByRole('gridcell', { name: /^B6 / }).click()
    await shown.view.getByRole('button', { name: 'Ask about B6' }).click()
    await shown.view.getByRole('textbox').fill('What is this?')
    await shown.view.getByRole('button', { name: 'Send' }).click()
    await until(() => Promise.resolve(shown.written.length), 1)
    expect(shown.written[0]).not.toContain('onerror')
    await shown.context.close()
  })
  it('T22 gives a chat app without any of this the link in words, and a file of somebody else nothing', async () => {
    const opened = await chat.call('open', { id: sheet }),
      url = Schema.decodeUnknownSync(Schema.String)(said(opened)['url'])
    expect(JSON.stringify(opened.content)).toContain(url)
    const { page, context } = await site.as(boss, url.slice(site.address.length))
    await page.getByRole('grid').waitFor()
    await context.close()
    const hidden = await chat.show({ id: 'a_0000000000000000' })
    await hidden.view.getByRole('alert').waitFor()
    expect(await hidden.view.getByRole('img').count()).toBe(0)
    expect(await hidden.view.getByRole('alert').innerText()).not.toMatch(/not_found|undefined/)
    await hidden.context.close()
  })
  it('T23 shows a large model at the place that the answer is about, and reaches the rest', async () => {
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Large' })),
      rows = 10_000,
      wide = 20
    for (let from = 0; from < rows; from += 5_000)
      await boss.edit(id, [
        {
          edit: 'setCells',
          at: `Sheet1!A${from + 1}`,
          values: Array.from({ length: 5_000 }, (_, i) =>
            Array.from({ length: wide }, (__, c) =>
              c % 4 === 3 ? `=SUM(A${from + i + 1}:C${from + i + 1})` : (from + i) * wide + c,
            ),
          ),
        },
      ])
    await agent.edit(id, [{ edit: 'setCells', at: 'Sheet1!E5000', values: [[42]] }])
    await (await chat.show({ id, place: 'Sheet1!E5000' })).firstPicture()
    const times: number[] = []
    for (let i = 0; i < 3; i++) {
      const shown = await chat.show({ id, place: `Sheet1!E${5_000 + i * 200}` })
      times.push(await shown.firstPicture())
      if (i === 0) {
        await shown.view.getByRole('gridcell', { name: 'E5000 42' }).waitFor()
        await shown.view.getByRole('button', { name: 'Rows below' }).click()
        await shown.view
          .getByRole('gridcell', { name: /^A50[2-9]\d / })
          .first()
          .waitFor()
      }
      await shown.context.close()
    }
    process.stdout.write(`first picture of 200,000 cells: ${times.join(', ')} ms\n`)
    expect(times).toHaveLength(3)
  }, 600_000)
})
