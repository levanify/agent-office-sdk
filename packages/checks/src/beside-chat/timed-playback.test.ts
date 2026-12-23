import { expect, it } from 'vitest'
import { agentOf, idIn } from '../server/test-office.ts'
import { overHttp } from '../server/over-http.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

const announced = {
  announced: {
    'edit deck addSlide': '2026-12-20',
    'edit deck setSlide': '2026-12-20',
  },
  able: {},
}
async function opened(site: Site, slides: number) {
  const { boss, shared } = await site.found()
  const agent = overHttp(await agentOf(boss), site.address).caller
  const id = idIn(await boss.do('create', { type: 'deck', title: 'Timed', in: shared }))
  for (let i = 0; i < slides; i++) await agent.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
  const { page, context } = await site.as(boss, '/files/' + id)
  const outline = () => agent.do('fetch', { id, what: 'outline' })
  const time = (slide: number, advanceMs: number) => ({ edit: 'setSlide', slide: 'Slide ' + slide, advanceMs })
  return { page, context, agent, id, outline, time }
}
it('D12 D06 plays times that were set during the show, pauses past the deadline and shows each slide once [cap:SL-50]', async () => {
  const site = await Site.open({ announced })
  try {
    const { page, context, agent, id, outline, time } = await opened(site, 3)
    const window = context.waitForEvent('page', { timeout: 10000 })
    await page.getByRole('button', { name: 'Presenter view', exact: true }).click({ timeout: 8000 })
    const audience = await window,
      slide = (n: number) => audience.getByLabel('Slide ' + n, { exact: true })
    await slide(1).waitFor({ timeout: 6000 })
    const panel = page.getByRole('dialog', { name: 'Presenter view', exact: true })
    const button = (name: string) => panel.getByRole('button', { name, exact: true })
    expect(await button('Play timings').count()).toBe(0)
    await agent.edit(id, [time(1, 1500), time(2, 1200)])
    const before = (await outline())['revision']
    await until(() => button('Play timings').count(), 1, 6)
    await button('Play timings').click()
    await button('Pause playback').click()
    await audience.waitForTimeout(1900)
    expect(await slide(1).count()).toBe(1)
    await button('Resume playback').click()
    await slide(2).waitFor({ timeout: 4000 })
    await slide(3).waitFor({ timeout: 4000 })
    await until(() => panel.getByRole('heading', { name: 'Last slide', exact: true }).count(), 1, 4)
    await audience.waitForTimeout(1600)
    expect(await slide(3).count()).toBe(1)
    expect((await outline())['revision']).toBe(before)
    await button('End show').click()
  } finally {
    await site.close()
  }
}, 90000)
