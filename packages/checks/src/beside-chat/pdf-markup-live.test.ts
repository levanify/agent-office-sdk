import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { sent } from '../server/changed-in-office.ts'
import { selectablePdf } from '../server/selectable-pdf.cases.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('L09 recovers the correct PDF search revision when undo and redo replies precede the live change [cap:ACTION-UNDO] [cap:PD-04] [cap:PD-29] [cap:CMD-PDF-HIGHLIGHT]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: { ...current, announced: { ...current.announced, 'edit pdf highlight': '2026-12-22' } },
  })
  try {
    const team = await company(site.office, 'find')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Selection',
        in: team.shared,
        from: await sent(team.boss, 'Selection.pdf', selectablePdf()),
      }),
    )
    const { page, context } = await site.window()
    await context.addCookies([{ name: 'office', value: team.boss.key, url: site.address }])
    let drop = false,
      lost = 0,
      connections = 0,
      requests = 0
    const closing = Promise.withResolvers<() => Promise<void>>()
    await page.routeWebSocket(/\/live$/, (client) => {
      const server = client.connectToServer()
      connections++
      closing.resolve(() => client.close())
      server.onMessage((message) => {
        if (drop) lost++
        else client.send(message)
      })
    })
    page.on('request', (request) => {
      if (request.url().endsWith('/v1/undo')) requests++
    })
    await page.goto(site.address + '/files/' + id)
    const { page: reader } = await site.as(await joins(site.office, team, 'reader', 'viewer'), '/files/' + id)
    const remote = () => reader.getByRole('img', { name: 'PDF page 1 of 2', exact: true }).getAttribute('src')
    const original = await remote()
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const query = page.getByRole('searchbox', { name: 'Find in PDF' })
    const match = page.getByText('1 of 3 matches', { exact: true })
    await query.fill('AB')
    await query.press('Enter')
    await match.waitFor()
    await button('Highlight match').click()
    await until(async () => (await remote()) !== original, true)
    const changed = await remote()
    const shown = () => page.getByRole('img', { name: 'PDF page 1 of 2', exact: true }).getAttribute('src')
    await until(shown, changed)
    await until(() => query.isEnabled(), true)
    const take = async (name: string, expected: string | null) => {
      lost = 0
      drop = true
      const reply = page.waitForResponse((r) => r.url().endsWith('/v1/undo') && r.status() === 200)
      await button(name).click()
      await (await reply).finished()
      await until(async () => lost > 0, true)
      await until(remote, expected)
      expect(await query.isDisabled()).toBe(true)
    }
    await take('Undo', original)
    await until(shown, original)
    await until(() => query.isEnabled(), true)
    drop = false
    await query.fill('AB')
    await query.press('Enter')
    await match.waitFor()
    expect(await button('Highlight match').isEnabled()).toBe(true)
    await take('Redo', changed)
    const before = connections
    drop = false
    await (
      await closing.promise
    )()
    await until(async () => connections > before, true)
    await until(shown, changed)
    await until(() => query.isEnabled(), true)
    expect(requests).toBe(2)
  } finally {
    await site.close()
  }
}, 240000)
