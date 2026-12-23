import { expect, it } from 'vitest'
import { agentOf, idIn } from '../server/test-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

const announced = {
  announced: Object.fromEntries(
    ['addSlide', 'addShape', 'setBuilds'].map((name) => ['edit deck ' + name, '2026-12-20']),
  ),
  able: {},
}
const slide = 'Slide 1',
  at = slide + '/Runner',
  trigger = slide + '/Start'
const origin = { left: true, middle: false, right: false, fixed: true }
const crossing = { left: false, middle: true, right: false, fixed: true }
const destination = { left: false, middle: false, right: true, fixed: true }
async function prepared(site: Site, ready: boolean) {
  const { boss, shared } = await site.found(),
    auth = await agentOf(boss),
    http = overHttp(auth, site.address).caller,
    mcp = overMcp(auth, site.address)
  const id = idIn(await boss.do('create', { type: 'deck', title: 'Click paths', in: shared }))
  await http.edit(id, [
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
  ])
  const shape = { edit: 'addShape', kind: 'rect', slide }
  await http.edit(id, [
    { ...shape, name: 'Start', position: { x: 40, y: 35, width: 155, height: 68 } },
    { ...shape, name: 'Runner', position: { x: 135, y: 190, width: 210, height: 160 }, look: { fill: '#FF0000' } },
    { ...shape, name: 'Fixed', position: { x: 415, y: 393, width: 130, height: 116 }, look: { fill: '#0000FF' } },
  ])
  if (ready)
    await mcp.edit(id, [
      { edit: 'setBuilds', slide, paths: [{ at, trigger, points: [{ x: 0.5, y: 0 }], durationMs: 1200 }] },
    ])
  const { page } = await site.as(boss, '/files/' + id)
  const player = page.getByRole('document', { name: slide, exact: true })
  const show = async () => {
    await page.getByRole('button', { name: 'Present', exact: true }).click({ timeout: 8000 })
    await player.waitFor({ timeout: 8000 })
  }
  const sample = () =>
    player.locator('canvas').evaluate((canvas) => {
      if (!(canvas instanceof HTMLCanvasElement)) throw new Error('No canvas')
      const context = canvas.getContext('2d')
      if (!context) throw new Error('No presentation context')
      const scale = Math.min(canvas.width / 960, canvas.height / 540)
      const rgb = (x: number, y: number) =>
        Array.from(
          context.getImageData(
            Math.round(canvas.width / 2 + (x - 480) * scale),
            Math.round(canvas.height / 2 + (y - 270) * scale),
            1,
            1,
          ).data,
        )
          .slice(0, 3)
          .join(',')
      const red = (x: number) => rgb(x, 270) === '255,0,0'
      return { left: red(240), middle: red(480), right: red(720), fixed: rgb(480, 451) === '0,0,255' }
    })
  return {
    page,
    player,
    show,
    sample,
    start: player.getByRole('button', { name: 'Play path from Start', exact: true }),
    read: () => http.read(id, { place: at }),
  }
}
it('D11 D12 saves a slide click path in the editor then removes it without editing placements [cap:SL-41] [cap:CMD-DECK-SET-BUILDS]', async () => {
  const site = await Site.open({ announced })
  try {
    const { page, read } = await prepared(site, false)
    const open = async () => {
      await page.getByRole('button', { name: /^Format \(/ }).click({ timeout: 8000 })
      return page.getByRole('region', { name: 'Click paths', exact: true })
    }
    const panel = await open()
    expect(await panel.count()).toBe(1)
    await panel.getByRole('combobox', { name: 'Moving object' }).selectOption({ label: 'Runner' })
    await panel.getByRole('combobox', { name: 'Click trigger' }).selectOption({ label: 'Start' })
    await panel.getByLabel('Horizontal percent', { exact: true }).fill('50')
    await panel.getByLabel('Vertical percent', { exact: true }).fill('0')
    await panel.getByLabel('Path duration in milliseconds', { exact: true }).fill('1200')
    await panel.getByRole('button', { name: 'Save click path', exact: true }).click()
    await until(async () => JSON.stringify(await read()), expect.stringMatching(/"motionPath":.*"Slide 1\/Start"/), 12)
    await page.reload()
    const restored = await open()
    await restored.getByRole('button', { name: 'Remove path for Runner' }).click({ timeout: 8000 })
    await until(async () => JSON.stringify(await read()).includes('motionPath'), false, 12)
  } finally {
    await site.close()
  }
}, 90000)
it('D11 D12 restarts a moving rectangle from the original position on click and keyboard while a neighbor stays still [cap:SL-41] [cap:CMD-DECK-SET-BUILDS]', async () => {
  const site = await Site.open({ announced })
  try {
    const { page, show, sample, start, read } = await prepared(site, true)
    const before = (await read())['revision']
    await page.emulateMedia({ reducedMotion: 'no-preference' })
    await show()
    expect(await start.count()).toBe(1)
    expect(await sample()).toEqual(origin)
    await start.click()
    await until(sample, crossing, 4)
    await until(sample, destination, 4)
    await start.press('Enter')
    await until(sample, origin, 2)
    await until(sample, crossing, 4)
    await page.keyboard.press('ArrowRight')
    await page.getByRole('document', { name: 'Slide 2', exact: true }).waitFor({ timeout: 5000 })
    await page.emulateMedia({ reducedMotion: 'reduce' })
    await page.keyboard.press('ArrowLeft')
    await start.waitFor({ timeout: 5000 })
    expect(await sample()).toEqual(origin)
    await start.press('Space')
    expect(await sample()).toEqual(destination)
    expect((await read())['revision']).toEqual(before)
  } finally {
    await site.close()
  }
}, 90000)
