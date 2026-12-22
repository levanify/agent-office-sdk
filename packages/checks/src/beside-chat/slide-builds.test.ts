import { expect, it } from 'vitest'
import { agentOf, idIn } from '../server/test-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

const announced = {
  announced: Object.fromEntries(
    ['addSlide', 'addShape', 'groupShapes', 'setBuilds', 'setNavigation'].map((name) => [
      'edit deck ' + name,
      '2026-12-20',
    ]),
  ),
  able: {},
}
async function open(site: Site, withEntrance: boolean) {
  const { boss, shared } = await site.found(),
    auth = await agentOf(boss),
    http = overHttp(auth, site.address).caller,
    mcp = overMcp(auth, site.address)
  const id = idIn(await boss.do('create', { type: 'deck', title: 'Motion', in: shared }))
  const slide = 'Slide 1',
    at = slide + '/Group 3'
  const rect = { edit: 'addShape', slide, kind: 'rect', look: { fill: '#FF0000' } }
  await http.edit(id, [
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
  ])
  await http.edit(id, [
    { ...rect, name: 'Sales', position: { x: 160, y: 100, width: 470, height: 245 } },
    { ...rect, name: 'Other', position: { x: 50, y: 60, width: 70, height: 85 } },
  ])
  await http.edit(id, [{ edit: 'groupShapes', shapes: [slide + '/Sales', slide + '/Other'], group: true }])
  const entrance = { at, phase: 'entrance', durationMs: 400 }
  const pulse = { at, phase: 'emphasis', durationMs: 600 }
  await mcp.edit(id, [
    { edit: 'setNavigation', at: slide + '/Sales', trigger: 'click', action: { slide: 'Slide 2' } },
    { edit: 'setBuilds', slide, builds: withEntrance ? [entrance, pulse] : [pulse] },
  ])
  const { page } = await site.as(boss, '/files/' + id)
  const show = async () => {
    await page.getByRole('button', { name: 'Present', exact: true }).click({ timeout: 8000 })
    await page.getByRole('document', { name: slide, exact: true }).waitFor({ timeout: 5000 })
  }
  const current = () => http.read(id, { place: at })
  const player = page.getByRole('document', { name: slide, exact: true })
  const position = player.getByRole('slider', { name: 'Build position in milliseconds' })
  const sample = () =>
    player.locator('canvas').evaluate((canvas) => {
      if (!(canvas instanceof HTMLCanvasElement)) throw new Error('Missing slide canvas')
      const context = canvas.getContext('2d')
      if (context === null) throw new Error('No canvas context')
      return Array.from(
        context.getImageData(Math.floor(canvas.width / 2), Math.floor(canvas.height / 2), 1, 1).data,
      ).slice(0, 3)
    })
  return { page, show, current, position, sample, player }
}

it('D11 D06 adds and reorders a grouped entrance before a pulse and plays the saved order after reload [cap:SL-39] [cap:CMD-DECK-SET-BUILDS]', async () => {
  const site = await Site.open({ announced })
  try {
    const { page, show, current, position, sample } = await open(site, false)
    await page.getByRole('button', { name: /^Format \(/ }).click({ timeout: 8000 })
    const panel = page.getByRole('region', { name: 'Object motion', exact: true })
    expect(await panel.count()).toBe(1)
    await panel.getByRole('combobox', { name: 'Build object' }).selectOption({ label: 'Group 3' })
    await panel.getByRole('combobox', { name: 'Build effect' }).selectOption({ label: 'Fade in' })
    await panel.getByLabel('Duration in milliseconds', { exact: true }).fill('400')
    await panel.getByRole('button', { name: 'Add build' }).click()
    await panel.getByRole('button', { name: 'Move build 2 earlier' }).click({ timeout: 9000 })
    await until(
      async () => JSON.stringify(await current()),
      expect.stringMatching(/"phase":"entrance".*"phase":"emphasis"/),
      12,
    )
    await page.reload()
    await show()
    await position.press('Home')
    expect(await sample()).toEqual([255, 255, 255])
    await position.press('End')
    expect(await sample()).toEqual([255, 0, 0])
  } finally {
    await site.close()
  }
}, 90000)

it('D11 D07 seeks the real group canvas and its link together and replays without mutating the slide [cap:SL-39] [cap:CMD-DECK-SET-BUILDS]', async () => {
  const site = await Site.open({ announced })
  try {
    const { show, current, position, sample, player } = await open(site, true)
    const before = (await current())['revision']
    await show()
    expect(await position.count()).toBe(1)
    const link = player.getByRole('link', { name: 'Go to slide 2' })
    await position.press('Home')
    expect(await link.count()).toBe(0)
    expect(await sample()).toEqual([255, 255, 255])
    await position.press('End')
    expect(await sample()).toEqual([255, 0, 0])
    expect(await link.count()).toBe(1)
    await player.getByRole('button', { name: 'Replay builds' }).click()
    await until(() => position.inputValue(), '1000', 5)
    expect(await sample()).toEqual([255, 0, 0])
    expect((await current())['revision']).toEqual(before)
    await link.click()
    await player.page().getByRole('document', { name: 'Slide 2', exact: true }).waitFor({ timeout: 5000 })
  } finally {
    await site.close()
  }
}, 90000)
