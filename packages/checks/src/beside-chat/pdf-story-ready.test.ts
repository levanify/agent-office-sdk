import { ownList } from '@office/server'
import { it, expect } from 'vitest'
import { company, idIn } from '../server/test-office.ts'
import { sent } from '../server/changed-in-office.ts'
import { storyPdf } from '../server/story-pdf.cases.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'

it('L09 waits for the saved PDF story revision before accepting a range or position change [cap:PD-08] [cap:PD-09] [cap:PD-10] [cap:CMD-PDF-SET-TEXT-BOX] [cap:CMD-PDF-SET-TEXT-STYLE] [cap:CMD-PDF-SET-TEXT-BOUNDS]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: {
      ...current,
      announced: {
        ...current.announced,
        'edit pdf setTextBox': '2026-12-22',
        'edit pdf setTextStyle': '2026-12-22',
        'edit pdf setTextBounds': '2026-12-22',
      },
    },
  })
  const live = Promise.withResolvers<void>()
  try {
    const team = await company(site.office, 'timing')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Proof',
        from: await sent(team.boss, 'Proof.pdf', storyPdf()),
        in: team.shared,
      }),
    )
    await team.boss.edit(id, [
      { edit: 'setTextBox', revision: 0, page: 1, text: 'Word', size: 10, box: { x: 2, y: 2, width: 80, height: 20 } },
    ])
    const { page, context } = await site.window()
    await context.addCookies([{ name: 'office', value: team.boss.key, url: site.address }])
    let hold = false,
      received = false
    await page.routeWebSocket(/\/live$/, (client) => {
      const server = client.connectToServer()
      server.onMessage(async (message) => {
        if (hold) {
          received = true
          await live.promise
        }
        client.send(message)
      })
    })
    await page.goto(site.address + '/files/' + id)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const field = (name: string) => page.getByRole('spinbutton', { name, exact: true })
    await openTools(page)
    await button('Text box').click()
    const text = page.getByRole('textbox', { name: 'Story text' })
    await text.fill('Updated')
    const before = await field('Range end').isDisabled()
    hold = true
    const response = page.waitForResponse((r) => r.url().endsWith('/v1/edit') && r.status() === 200)
    await button('Save text').click()
    await (await response).finished()
    await until(async () => received, true)
    expect([
      before,
      await field('Range end').isDisabled(),
      await field('Width').isDisabled(),
      await button('Apply style').isDisabled(),
    ]).toEqual([true, true, true, true])
    hold = false
    live.resolve()
    await until(() => field('Range end').inputValue(), '7')
    expect(await field('Width').isEnabled()).toBe(true)
    expect(await button('Apply style').isEnabled()).toBe(true)
    expect(await text.inputValue()).toBe('Updated')
  } finally {
    live.resolve()
    await site.close()
  }
}, 240000)
