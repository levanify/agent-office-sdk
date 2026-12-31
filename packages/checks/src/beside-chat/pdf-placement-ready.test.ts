import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { Result, Schema } from 'effect'
import { readAs } from '@office/core'
import { company, idIn } from '../server/test-office.ts'
import { sent } from '../server/changed-in-office.ts'
import { placedPdf } from '../server/placed-pdf.cases.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'
it('L09 waits for placement geometry before offering the first click on a zoomed PDF page [cap:PD-16] [cap:CMD-PDF-IMAGE-ROTATION]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: { ...current, announced: { ...current.announced, 'edit pdf imageRotation': '2026-12-22' } },
  })
  const held = Promise.withResolvers<void>()
  try {
    const team = await company(site.office, 'geometry')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Geometry',
        in: team.shared,
        from: await sent(team.boss, 'Geometry.pdf', placedPdf()),
      }),
    )
    const { page, context } = await site.window({ width: 1050, height: 900 })
    await context.addCookies(team.boss.cookies(site.address))
    const area = Schema.Struct({
      id: Schema.Literal(id),
      what: Schema.Literal('object'),
      place: Schema.Literal('page 1'),
    })
    let requested = false
    await page.route('**/v1/fetch', async (route) => {
      const request = route.request()
      if (request.method() === 'POST' && Result.isSuccess(readAs(area, request.postDataJSON()))) {
        requested = true
        await held.promise
      }
      await route.continue()
    })
    await page.goto(site.address + '/files/' + id)
    await until(async () => requested, true)
    await page.getByRole('button', { name: 'Zoom in', exact: true }).click()
    await page.getByRole('button', { name: /^Zoom, \d+%$/ }).waitFor()
    const art = page.getByRole('img', { name: 'PDF page 1 of 2', exact: true })
    await art.waitFor()
    expect(await page.locator('.pdf-art').count()).toBe(0)
    held.resolve()
    await page.locator('.pdf-art').first().waitFor()
    const box = await art.boundingBox()
    if (!box) throw Error('Missing page picture')
    await page.mouse.click(box.x + box.width * 0.6, box.y + box.height * 0.45)
    await until(() => page.getByRole('combobox', { name: 'PDF image' }).inputValue(), 'i_A')
  } finally {
    held.resolve()
    await site.close()
  }
}, 240000)
