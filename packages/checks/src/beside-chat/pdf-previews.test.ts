import { expect, it } from 'vitest'
import { Result, Schema } from 'effect'
import { readAs } from '@office/core'
import { company, idIn, joins } from '../server/test-office.ts'
import { sent } from '../server/changed-in-office.ts'
import { ordinaryPdf } from '../server/ordinary-pdf.cases.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('L09 loads full PDF pages only near what is in view and reuses visible thumbnails [cap:PD-02]', async () => {
  const site = await Site.open({ pdfPages: true })
  try {
    const team = await company(site.office, 'press')
    const viewer = await joins(site.office, team, 'guest', 'viewer')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Preview',
        in: team.shared,
        from: await sent(
          team.boss,
          'Preview.pdf',
          await ordinaryPdf(Array.from({ length: 30 }, (_, i) => ['Page ' + (i + 1)])),
        ),
      }),
    )
    const { page, context } = await site.window({ width: 680, height: 720 })
    await context.addCookies(viewer.cookies(site.address))
    const places: string[] = []
    const picture = Schema.Struct({ id: Schema.Literal(id), what: Schema.Literal('picture'), place: Schema.String })
    page.on('request', (request) => {
      if (request.method() === 'POST' && new URL(request.url()).pathname === '/v1/fetch') {
        const input = readAs(picture, request.postDataJSON())
        if (Result.isSuccess(input)) places.push(input.success.place)
      }
    })
    await page.goto(site.address + '/files/' + id)
    const preview = (n: number) => page.getByRole('button', { name: 'Show page ' + n, exact: true })
    const full = (n: number) => page.getByRole('img', { name: 'PDF page ' + n + ' of 30', exact: true })
    await full(1).waitFor()
    for (const n of [1, 2]) await preview(n).locator('img').waitFor()
    const thumbnails = () => places.filter((place) => place.startsWith('pdf.thumbnails '))
    const pages = () => places.filter((place) => place.startsWith('page '))
    expect(thumbnails().length).toBeLessThan(15)
    expect(pages()).toContain('page 1')
    expect(pages().length).toBeLessThan(5)
    expect(await preview(1).getAttribute('aria-current')).toBe('page')
    await preview(30).focus()
    await page.keyboard.press('Enter')
    await full(30).waitFor()
    await until(() => preview(30).getAttribute('aria-current'), 'page')
    expect(await full(1).count()).toBe(0)
    expect(pages()).not.toContain('page 15')
    const asked = places.length
    await preview(1).click()
    await full(1).waitFor()
    await until(() => preview(1).getAttribute('aria-current'), 'page')
    expect(places.slice(asked)).not.toContain('page 1')
    expect((await viewer.read(id, { what: 'outline' }))['revision']).toBe(0)
  } finally {
    await site.close()
  }
}, 240_000)
