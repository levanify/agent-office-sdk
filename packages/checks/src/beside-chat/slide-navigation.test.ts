import { expect, it } from 'vitest'
import { agentOf, idIn } from '../server/test-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

const announced = {
  announced: Object.fromEntries(
    ['addSlide', 'addShape', 'setSlide', 'setNavigation'].map((name) => ['edit deck ' + name, '2026-12-20']),
  ),
  able: {},
}
async function prepared(site: Site) {
  const { boss, shared } = await site.found(),
    auth = await agentOf(boss),
    http = overHttp(auth, site.address).caller,
    mcp = overMcp(auth, site.address)
  const id = idIn(await boss.do('create', { type: 'deck', title: 'Training', in: shared }))
  for (let i = 0; i < 4; i++) await http.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
  const shape = {
    edit: 'addShape',
    kind: 'rect',
    name: 'Details',
    text: 'Show more',
    position: { x: 160, y: 120, width: 525, height: 230 },
  }
  const at = 'Slide 1/Details'
  await http.edit(id, [
    { ...shape, slide: 'Slide 1' },
    { ...shape, slide: 'Slide 2', text: 'Go back' },
    {
      ...shape,
      slide: 'Slide 1',
      name: 'Explore',
      text: 'Overview',
      position: { x: 30, y: 30, width: 150, height: 60 },
    },
    { edit: 'setSlide', slide: 'Slide 2', hidden: true },
  ])
  await mcp.edit(id, [
    { edit: 'setNavigation', at, trigger: 'click', action: { slide: 'Slide 2' } },
    { edit: 'setNavigation', at: 'Slide 2/Details', trigger: 'click', action: { return: true } },
    { edit: 'setNavigation', at: 'Slide 1/Explore', trigger: 'hover', action: { sequence: ['Slide 4', 'Slide 3'] } },
  ])
  const { page } = await site.as(boss, '/files/' + id)
  const slide = (n: number) => page.getByRole('document', { name: 'Slide ' + n, exact: true })
  const show = async () => {
    await page.getByRole('button', { name: 'Present', exact: true }).click({ timeout: 8000 })
    await slide(1).waitFor({ timeout: 8000 })
  }
  return { page, slide, show, content: async () => JSON.stringify(await http.read(id, { place: at })) }
}
it('D06 D07 returns from a hidden slide, pauses actions on blackout and resumes a hover sequence [cap:SL-37]', async () => {
  const site = await Site.open({ announced })
  try {
    const { page, slide, show } = await prepared(site)
    await show()
    await slide(1).getByRole('link', { name: 'Go to slide 2' }).click({ timeout: 5000 })
    await slide(2).waitFor({ timeout: 5000 })
    await page.keyboard.press('b')
    expect(await slide(2).getByRole('link').count()).toBe(0)
    await page.keyboard.press('b')
    const back = slide(2).getByRole('link', { name: 'Return to previous slide' })
    expect(await back.count()).toBe(1)
    await back.focus()
    await page.keyboard.press('Enter')
    const start = slide(1).getByRole('link', { name: 'Play slides 4, 3 on hover' })
    await start.hover({ timeout: 5000 })
    await slide(4).waitFor({ timeout: 5000 })
    await page.keyboard.press('ArrowRight')
    await slide(3).waitFor({ timeout: 5000 })
    await page.keyboard.press('ArrowLeft')
    await slide(4).waitFor({ timeout: 5000 })
    await page.mouse.move(4, 4)
    await page.keyboard.press('ArrowRight')
    await slide(3).waitFor({ timeout: 5000 })
    await page.keyboard.press('ArrowRight')
    await slide(1).waitFor({ timeout: 5000 })
    await page.keyboard.press('ArrowRight')
    await slide(3).waitFor({ timeout: 5000 })
    expect(await slide(2).count()).toBe(0)
  } finally {
    await site.close()
  }
}, 90000)
it('D06 D07 edits a click sequence in the selection panel, validates destinations and replays after reload [cap:SL-37]', async () => {
  const site = await Site.open({ announced })
  try {
    const { page, slide, show, content } = await prepared(site)
    await page.locator('.ao-slide-scroll').first().click({ timeout: 10000 })
    await page.getByRole('button', { name: /^Format \(/ }).click({ timeout: 8000 })
    const action = page.getByRole('combobox', { name: 'On click', exact: true })
    expect(await action.count()).toBe(1)
    await action.selectOption({ label: 'Play a sequence' })
    const field = page.getByLabel('Click sequence', { exact: true }),
      save = page.getByRole('button', { name: 'Save click sequence' })
    await field.fill('4, 99')
    expect(await save.isDisabled()).toBe(true)
    await field.fill('4, 2')
    await save.click()
    await until(content, expect.stringContaining('"sequence":["Slide 4","Slide 2"]'), 12)
    await page.reload()
    await show()
    await slide(1).getByRole('link', { name: 'Play slides 4, 2', exact: true }).click({ timeout: 5000 })
    await slide(4).waitFor({ timeout: 5000 })
    await page.keyboard.press('ArrowRight')
    await slide(2).waitFor({ timeout: 5000 })
    await page.keyboard.press('ArrowRight')
    await slide(1).waitFor({ timeout: 5000 })
    expect(await slide(1).getByRole('link').count()).toBe(2)
  } finally {
    await site.close()
  }
}, 90000)
