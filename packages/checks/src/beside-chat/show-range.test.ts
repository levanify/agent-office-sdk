import { expect, it } from 'vitest'
import { agentOf, idIn } from '../server/test-office.ts'
import { overHttp } from '../server/over-http.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

const announced = {
  announced: {
    'edit deck addSlide': '2026-12-20',
    'edit deck setSlide': '2026-12-20',
    'edit deck setShow': '2026-12-23',
  },
  able: {},
}
async function opened(site: Site, slides: number) {
  const { boss, shared } = await site.found()
  const agent = overHttp(await agentOf(boss), site.address).caller
  const id = idIn(await boss.do('create', { type: 'deck', title: 'Timed', in: shared }))
  for (let i = 0; i < slides; i++) await agent.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
  const { page } = await site.as(boss, '/files/' + id)
  const outline = () => agent.do('fetch', { id, what: 'outline' })
  const time = (slide: number, advanceMs: number) => ({ edit: 'setSlide', slide: 'Slide ' + slide, advanceMs })
  return { page, agent, id, outline, time }
}
it('D12 D06 repeats only the slides chosen in the Format panel on time and by hand until the setting is cleared [cap:SL-50] [cap:CMD-DECK-SET-SHOW]', async () => {
  const site = await Site.open({ announced })
  try {
    const { page, agent, id, outline, time } = await opened(site, 4)
    await agent.edit(id, [time(2, 1200), time(3, 1200)])
    const about = async () => JSON.stringify(await outline())
    await page.getByRole('button', { name: /^Format \(/ }).click({ timeout: 8000 })
    const repeat = page.getByRole('checkbox', { name: 'Repeat until stopped', exact: true }),
      range = page.getByRole('textbox', { name: 'Slides in the show', exact: true })
    await until(() => repeat.count(), 1, 6)
    await repeat.click()
    await range.fill('2-3')
    await range.press('Enter')
    await until(about, expect.stringContaining('The show repeats slides 2 to 3'), 8)
    const before = (await outline())['revision']
    const slide = (n: number) => page.getByRole('document', { name: 'Slide ' + n, exact: true })
    await page.getByRole('button', { name: 'Present', exact: true }).click()
    await slide(2).waitFor({ timeout: 6000 })
    await slide(3).waitFor({ timeout: 4000 })
    await slide(2).waitFor({ timeout: 4000 })
    await agent.edit(id, [{ edit: 'setSlide', slide: 'Slide 3', advanceMs: null }])
    await page.keyboard.press('End')
    await slide(3).waitFor({ timeout: 4000 })
    await page.keyboard.press('ArrowRight')
    await slide(2).waitFor({ timeout: 4000 })
    await page.keyboard.press('Escape')
    expect((await outline())['revision']).toBe(Number(before) + 1)
    await repeat.click()
    await range.fill('')
    await range.press('Enter')
    await until(about, expect.not.stringContaining('The show'), 8)
  } finally {
    await site.close()
  }
}, 90000)
