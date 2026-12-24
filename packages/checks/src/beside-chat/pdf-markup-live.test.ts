import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { sent } from '../server/changed-in-office.ts'
import { selectablePdf } from '../server/selectable-pdf.cases.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'

async function trial(mode: 'silent' | 'reconnect') {
  const snapshot = Promise.withResolvers<void>()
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
    let armed = false,
      held = false,
      requests = 0,
      connections = 0
    let intercepted = false
    const lost = Promise.withResolvers<() => Promise<void>>()
    await page.routeWebSocket(/\/live$/, (client) => {
      const server = client.connectToServer()
      connections++
      let silent = false
      server.onMessage((message) => {
        if (armed && mode === 'silent' && String(message).includes('"kind":"closed"')) {
          silent = true
          intercepted = true
          lost.resolve(() => client.close())
        } else client.send(message)
      })
      server.onClose(async () => {
        if (!silent) await client.close()
      })
    })
    await page.route('**/snapshot', async (route) => {
      if (armed && mode === 'reconnect') {
        const response = await route.fetch()
        held = true
        await snapshot.promise
        await route.fulfill({ response })
      } else await route.continue()
    })
    page.on('request', (request) => {
      if (request.url().endsWith('/v1/undo')) requests++
    })
    await page.goto(site.address + '/files/' + id)
    const { page: reader } = await site.as(await joins(site.office, team, 'reader', 'viewer'), '/files/' + id)
    await openTools(reader)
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
    const before = connections
    armed = true
    const reply = page.waitForResponse((r) => r.url().endsWith('/v1/undo') && r.status() === 200)
    await button('Undo').click()
    await (await reply).finished()
    await until(remote, original)
    if (mode === 'silent') {
      await until(async () => intercepted, true)
      const close = await lost.promise
      expect(await query.isDisabled()).toBe(true)
      await until(shown, original)
      await until(() => query.isEnabled(), true)
      expect(connections).toBe(before)
      armed = false
      await close()
    } else {
      await until(async () => held, true)
      expect(await query.isDisabled()).toBe(true)
      armed = false
      snapshot.resolve()
    }
    await until(async () => connections > before, true)
    await until(shown, original)
    await until(() => query.isEnabled(), true)
    await query.fill('AB')
    await query.press('Enter')
    await match.waitFor()
    expect(await button('Highlight match').isEnabled()).toBe(true)
    await button('Redo').click()
    await until(remote, changed)
    await until(shown, changed)
    await until(() => query.isEnabled(), true)
    return requests
  } finally {
    snapshot.resolve()
    await site.close()
  }
}
it('L09 recovers PDF search when a silent socket loses the reload after undo [cap:ACTION-UNDO] [cap:PD-04] [cap:PD-29] [cap:CMD-PDF-HIGHLIGHT]', async () => {
  expect(await trial('silent')).toBe(2)
}, 240000)
it('L09 waits for the restored PDF snapshot when reconnecting after undo [cap:ACTION-UNDO] [cap:PD-04] [cap:PD-29] [cap:CMD-PDF-HIGHLIGHT]', async () => {
  expect(await trial('reconnect')).toBe(2)
}, 240000)
