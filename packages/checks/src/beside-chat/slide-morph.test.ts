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
async function prepared(site: Site, native: boolean) {
  const { boss, shared } = await site.found(),
    auth = await agentOf(boss),
    http = overHttp(auth, site.address).caller,
    mcp = overMcp(auth, site.address)
  const id = idIn(await boss.do('create', { type: 'deck', title: 'Object morph', in: shared }))
  for (const [index, slide] of ['Slide 1', 'Slide 2'].entries()) {
    await http.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    const position =
      index === 0
        ? { x: 50, y: 170, width: 260, height: 200 }
        : { x: 620, y: 140, width: 300, height: 260, rotation: 30 }
    await http.edit(id, [
      { edit: 'addShape', slide, kind: 'rect', name: '!!Revenue', position, look: { fill: '#FF0000' } },
    ])
  }
  const place = 'Slide 2/!!Revenue'
  await mcp.edit(id, [{ edit: 'setNavigation', at: place, trigger: 'click', action: { slide: 'Slide 1' } }])
  if (native) await mcp.edit(id, [{ edit: 'setSlide', slide: 'Slide 2', transition: 'morph', transitionSpeed: 'slow' }])
  const { page } = await site.as(boss, '/files/' + id)
  const slide = (index: number) => page.getByRole('document', { name: 'Slide ' + index, exact: true })
  const show = async () => {
    await page.getByRole('button', { name: 'Present', exact: true }).click({ timeout: 8000 })
    await slide(1).waitFor({ timeout: 5000 })
    await page.keyboard.press('ArrowRight')
    await slide(2).waitFor({ timeout: 5000 })
  }
  const sample = () =>
    slide(2).evaluate((element) => {
      const canvas = element.querySelector('canvas'),
        link = element.querySelector('[role="link"]')?.getBoundingClientRect()
      const context = canvas?.getContext('2d')
      if (!canvas || !context) throw new Error('Missing presentation canvas')
      const x = Math.floor(canvas.width / 2),
        y = Math.floor(canvas.height / 2)
      const pixel = Array.from(context.getImageData(x, y, 1, 1).data).slice(0, 3)
      const at = canvas.getBoundingClientRect(),
        mid = at.x + at.width / 2
      return { pixel, over: link !== undefined && link.left < mid && link.right > mid }
    })
  return { page, show, slide, sample, current: () => http.read(id, { place }) }
}
it('D12 D06 picks object morph in the slide panel and reopens the matched target [cap:SL-40] [cap:CMD-DECK-SET-SLIDE]', async () => {
  const site = await Site.open({ announced })
  try {
    const { page, current } = await prepared(site, false)
    const select = async () => {
      await page.getByRole('option', { name: /^Slide 2/ }).click({ timeout: 8000 })
      await page.getByRole('button', { name: /^Format \(/ }).click({ timeout: 8000 })
      return page.getByRole('combobox', { name: 'Transition', exact: true })
    }
    const choice = await select()
    expect(await choice.getByRole('option', { name: 'Morph objects' }).count()).toBe(1)
    await choice.selectOption({ label: 'Morph objects' })
    await until(async () => JSON.stringify(await current()), expect.stringContaining('Slide 1/!!Revenue'), 10)
    await page.reload()
    expect(await (await select()).inputValue()).toBe('morph')
  } finally {
    await site.close()
  }
}, 90000)
it('D12 D06 moves a red rectangle and its link across the center then skips motion on request [cap:SL-40] [cap:CMD-DECK-SET-SLIDE]', async () => {
  const site = await Site.open({ announced })
  try {
    const { page, show, slide, sample, current } = await prepared(site, true)
    const before = (await current())['revision']
    await page.emulateMedia({ reducedMotion: 'no-preference' })
    await show()
    await until(sample, { pixel: [255, 0, 0], over: true }, 3)
    const final = { pixel: [255, 255, 255], over: false }
    await until(sample, final, 4)
    const back = slide(2).getByRole('link', { name: 'Go to slide 1' })
    await back.click()
    await slide(1).waitFor({ timeout: 5000 })
    await page.emulateMedia({ reducedMotion: 'reduce' })
    await page.keyboard.press('ArrowRight')
    await slide(2).waitFor({ timeout: 5000 })
    expect(await sample()).toEqual(final)
    const box = await back.boundingBox(),
      screen = await slide(2).boundingBox()
    if (!box || !screen) throw new Error('Missing final link')
    expect(box.x + box.width / 2).toBeGreaterThan(screen.x + screen.width / 2)
    expect((await current())['revision']).toEqual(before)
  } finally {
    await site.close()
  }
}, 90000)
