import { expect, it } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { sent } from '../server/changed-in-office.ts'
import { mixedPdf } from '../server/mixed-pdf.cases.ts'
import { openTools } from './hands.ts'
import { Site } from './site.ts'

it('L09 opens the requested scanned page and renders rotated art without exposing a PDF source [cap:PD-01]', async () => {
  const site = await Site.open({ pdfPages: true })
  try {
    const team = await company(site.office, 'press')
    const viewer = await joins(site.office, team, 'guest', 'viewer')
    const upload = async (title: string, bytes: Uint8Array) =>
      idIn(
        await team.boss.do('create', {
          type: 'pdf',
          title,
          in: team.shared,
          from: await sent(team.boss, title + '.pdf', bytes),
        }),
      )
    const id = await upload('Two pages', mixedPdf())
    const { page, problems } = await site.as(viewer, '/files/' + id + '?place=page%202', { width: 640, height: 720 })
    await openTools(page)
    const scan = page.getByRole('img', { name: 'PDF page 2 of 2', exact: true })
    const art = page.getByRole('img', { name: 'PDF page 1 of 2', exact: true })
    const sample = async (image: typeof art) =>
      image.evaluate(async (element) => {
        if (!(element instanceof HTMLImageElement)) throw Error('Expected a rendered page')
        await element.decode()
        const canvas = document.createElement('canvas')
        canvas.width = element.naturalWidth
        canvas.height = element.naturalHeight
        const context = canvas.getContext('2d')
        if (context === null) throw Error('No pixel reader')
        context.drawImage(element, 0, 0)
        const pixel = (x: number, y: number) => Array.from(context.getImageData(x, y, 1, 1).data)
        return {
          width: canvas.width,
          height: canvas.height,
          inside: pixel(10, 10),
          outside: pixel(100, 100),
          png: element.src.startsWith('data:image/png;base64,'),
        }
      })
    const first = await sample(scan)
    expect(first).toMatchObject({ width: 400, height: 200, png: true })
    expect(first.inside[3]).toBe(255)
    await page.getByRole('button', { name: 'Previous page', exact: true }).click()
    const second = await sample(art)
    expect(second).toMatchObject({ width: 140, height: 360, inside: [0, 0, 255, 255], png: true })
    expect(second.outside).not.toEqual(second.inside)
    await page.getByRole('button', { name: 'Next page', exact: true }).click()
    expect(await sample(scan)).toEqual(first)
    expect((await viewer.read(id, { what: 'outline' }))['revision']).toBe(0)
    expect(problems.filter((problem) => !/401|422/.test(problem))).toEqual([])
    const limited = await upload('Limited', mixedPdf('BT ET'))
    await page.goto(site.address + '/files/' + limited + '?place=page%202')
    await page
      .getByRole('alert')
      .filter({ hasText: /page 2/i })
      .waitFor()
    expect(await scan.count()).toBe(0)
    await page.getByRole('button', { name: 'Previous page', exact: true }).click()
    expect(await sample(art)).toEqual(second)
  } finally {
    await site.close()
  }
}, 240_000)
