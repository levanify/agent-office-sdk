import { storyPdf } from '../server/story-pdf.cases.ts'
import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { pageStory } from '../server/page-story.cases.ts'
import { sent } from '../server/changed-in-office.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'

it('L09 paints managed text along the rotated PDF page axis and restores it on undo [cap:PD-22] [cap:CMD-PDF-ROTATE-PAGES]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: { ...current, announced: { ...current.announced, 'edit pdf rotatePages': '2026-12-22' } },
  })
  try {
    const team = await company(site.office, 'script')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Quarter',
        in: team.shared,
        from: await sent(team.boss, 'Quarter.pdf', pageStory(storyPdf())),
      }),
    )
    const { page } = await site.as(team.boss, '/files/' + id)
    await openTools(page)
    const viewer = await site.as(await joins(site.office, team, 'guest', 'viewer'), '/files/' + id)
    await openTools(viewer.page)
    const image = viewer.page.getByRole('img', { name: 'PDF page 1 of 2', exact: true })
    const painted = () =>
      image.evaluate(async (element) => {
        if (!(element instanceof HTMLImageElement)) throw Error('Expected the page preview')
        await element.decode()
        const canvas = document.createElement('canvas')
        canvas.width = element.naturalWidth
        canvas.height = element.naturalHeight
        const context = canvas.getContext('2d')
        if (context === null) throw Error('Missing PDF pixels')
        context.drawImage(element, 0, 0)
        const ink = (x: number, y: number, width: number, height: number) => {
          const { data } = context.getImageData(x, y, width, height)
          return data.some((value, i) => i % 4 === 0 && value < 120 && (data[i + 3] ?? 0) > 120)
        }
        return [canvas.width, canvas.height, ink(20, 18, 64, 48), ink(134, 20, 48, 64)]
      })
    const original = [400, 200, true, false]
    const rotated = [200, 400, false, true]
    await until(painted, original)
    expect(await viewer.page.getByRole('button', { name: 'Arrange pages', exact: true }).count()).toBe(0)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    await button('Arrange pages').click()
    await page.getByLabel('Clockwise orientation').selectOption('90')
    await button('Apply rotation').click()
    await until(painted, rotated)
    await viewer.page.reload()
    await openTools(viewer.page)
    await until(painted, rotated)
    await button('Undo').click()
    await until(painted, original)
  } finally {
    await site.close()
  }
}, 240_000)
