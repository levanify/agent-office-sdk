import { expect, it } from 'vitest'
import { z } from 'zod'
import { company, idIn, joins } from '../server/test-office.ts'
import { sent } from '../server/changed-in-office.ts'
import { mixedPdf } from '../server/mixed-pdf.cases.ts'
import { Site } from './site.ts'

it('L09 loads full PDF pages only when selected and reuses visible thumbnails [cap:PD-02]', async () => {
  const site = await Site.open({ pdfPages: true })
  try {
    const team = await company(site.office, 'press')
    const viewer = await joins(site.office, team, 'guest', 'viewer')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Preview',
        in: team.shared,
        from: await sent(team.boss, 'Preview.pdf', mixedPdf()),
      }),
    )
    const { page, context } = await site.window({ width: 680, height: 720 })
    await context.addCookies([{ name: 'office', value: viewer.key, url: site.address }])
    const places: string[] = []
    const picture = z.object({ id: z.literal(id), what: z.literal('picture'), place: z.string() })
    page.on('request', (request) => {
      if (request.method() === 'POST' && new URL(request.url()).pathname === '/v1/fetch') {
        const input = picture.safeParse(request.postDataJSON())
        if (input.success) places.push(input.data.place)
      }
    })
    await page.goto(site.address + '/files/' + id)
    const preview = (n: number) => page.getByRole('button', { name: 'Show page ' + n, exact: true })
    const full = (n: number) => page.getByRole('img', { name: 'PDF page ' + n + ' of 2', exact: true })
    await full(1).waitFor()
    for (const n of [1, 2]) await preview(n).locator('img').waitFor()
    expect(places.filter((place) => place.startsWith('pdf.thumbnails '))).toHaveLength(2)
    expect(places.filter((place) => !place.startsWith('pdf.thumbnails '))).toEqual(['page 1'])
    expect(await preview(1).getAttribute('aria-current')).toBe('page')
    await preview(2).focus()
    await page.keyboard.press('Enter')
    await full(2).waitFor()
    expect(await preview(2).getAttribute('aria-current')).toBe('page')
    expect(await full(1).count()).toBe(0)
    expect(places.filter((place) => !place.startsWith('pdf.thumbnails '))).toEqual(['page 1', 'page 2'])
    await preview(1).click()
    await full(1).waitFor()
    expect(places.filter((place) => place.startsWith('pdf.thumbnails '))).toHaveLength(2)
    expect((await viewer.read(id, { what: 'outline' }))['revision']).toBe(0)
  } finally {
    await site.close()
  }
}, 240_000)
