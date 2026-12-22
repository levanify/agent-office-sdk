import { expect, it } from 'vitest'
import { OfficePackage } from '@office/ooxml'
import { given } from '../server/changed-in-office.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

const announced = { announced: { 'edit deck addSlide': '2026-12-20', 'edit deck setSlide': '2026-12-20' }, able: {} }
async function prepared(site: Site) {
  const { boss, shared } = await site.found(),
    auth = await agentOf(boss),
    http = overHttp(auth, site.address).caller,
    mcp = overMcp(auth, site.address)
  const id = idIn(await boss.do('create', { type: 'deck', title: 'Transitions', in: shared }))
  for (let i = 0; i < 4; i++) await http.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
  const { page } = await site.as(boss, '/files/' + id)
  const slide = (n: number) => page.getByRole('document', { name: 'Slide ' + n, exact: true })
  const show = async () => {
    await page.getByRole('button', { name: 'Present', exact: true }).click({ timeout: 8000 })
    await slide(1).waitFor({ timeout: 8000 })
  }
  const animations = async (n: number) =>
    slide(n).evaluate((element) =>
      element.getAnimations({ subtree: true }).map((animation) => {
        const effect = animation.effect
        const first = effect instanceof KeyframeEffect ? effect.getKeyframes()[0] : undefined
        return {
          duration: effect?.getTiming().duration,
          opacity: first?.['opacity'],
          transform: first?.['transform'],
          clip: first?.['clipPath'],
        }
      }),
    )
  return {
    page,
    slide,
    show,
    animations,
    outline: () => http.do('fetch', { id, what: 'outline' }),
    exported: async () => OfficePackage.open(await given(boss, id)),
    timings: async () =>
      mcp.edit(id, [
        { edit: 'setSlide', slide: 'Slide 1', advanceMs: 850 },
        { edit: 'setSlide', slide: 'Slide 2', hidden: true },
        { edit: 'setSlide', slide: 'Slide 3', transition: 'push', transitionSpeed: 'med', advanceMs: 1400 },
        { edit: 'setSlide', slide: 'Slide 4', transition: 'wipe', transitionSpeed: 'slow' },
      ]),
  }
}
it('D12 D06 plays a saved native fade in full screen and suppresses it under reduced motion without editing the deck [cap:SL-38] [cap:CMD-DECK-SET-SLIDE]', async () => {
  const site = await Site.open({ announced })
  try {
    const { page, slide, show, animations, outline, exported } = await prepared(site)
    await page.emulateMedia({ reducedMotion: 'no-preference' })
    await page.getByRole('button', { name: /^Format \(/ }).click({ timeout: 8000 })
    await page.getByRole('combobox', { name: 'Transition', exact: true }).selectOption({ label: 'Fade' })
    await page.getByRole('combobox', { name: 'Transition speed', exact: true }).selectOption({ label: 'Slow' })
    await until(async () => JSON.stringify(await outline()), expect.stringContaining('slow fade'), 10)
    const pack = await exported()
    const first = pack.relations('ppt/presentation.xml').find((r) => r.type.endsWith('/slide'))?.target
    if (first === undefined) throw new Error('Missing slide')
    expect(pack.text(first)).toContain('p:fade')
    const before = (await outline())['revision']
    await show()
    expect(await animations(1)).toMatchObject([{ duration: 1000, opacity: '0' }])
    await page.keyboard.press('ArrowRight')
    await slide(2).waitFor({ timeout: 5000 })
    expect(await animations(2)).toEqual([])
    await page.emulateMedia({ reducedMotion: 'reduce' })
    await page.keyboard.press('Home')
    await slide(1).waitFor({ timeout: 5000 })
    expect(await animations(1)).toEqual([])
    expect((await outline())['revision']).toEqual(before)
  } finally {
    await site.close()
  }
}, 90000)
it('D12 D06 advances on time past a hidden destination and cancels the departing slide timer after manual navigation [cap:SL-38] [cap:CMD-DECK-SET-SLIDE]', async () => {
  const site = await Site.open({ announced })
  try {
    const { page, slide, show, animations, timings, outline } = await prepared(site)
    await timings()
    await page.reload()
    await page.emulateMedia({ reducedMotion: 'no-preference' })
    await show()
    await until(() => slide(3).count(), 1, 5)
    expect(await animations(3)).toMatchObject([{ duration: 650, transform: 'translateX(100%)' }])
    await page.keyboard.press('ArrowRight')
    await slide(4).waitFor({ timeout: 5000 })
    const effects = await animations(4)
    expect(effects).toMatchObject([{ duration: 1000 }])
    expect(effects[0]?.clip).toContain('100%')
    await page.keyboard.press('b')
    await until(() => slide(4).locator('canvas').count(), 0, 4)
    await page.keyboard.press('b')
    await until(() => slide(4).locator('canvas').count(), 1, 4)
    await page.emulateMedia({ reducedMotion: 'reduce' })
    await page.keyboard.press('Home')
    await slide(1).waitFor({ timeout: 5000 })
    await until(() => slide(3).count(), 1, 5)
    expect(await animations(3)).toEqual([])
    await until(() => slide(4).count(), 1, 5)
    expect(await animations(4)).toEqual([])
    expect(JSON.stringify(await outline())).toContain('advance after 1400 ms')
  } finally {
    await site.close()
  }
}, 90000)
