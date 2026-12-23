import { expect, it } from 'vitest'
import { idIn, joins, numberIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

async function preview(type: 'document' | 'deck') {
  const site = await Site.open()
  try {
    const team = await site.found()
    const { boss, shared } = team
    const mia = await joins(site.office, team, 'mia', 'editor')
    const id = idIn(await boss.do('create', { type, title: 'Review', in: shared }))
    const version = async () => numberIn(await boss.read(id, { what: 'outline' }))
    if (type === 'document') {
      await boss.edit(id, [
        { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Body' }, { paragraph: 'Appendix' }] },
      ])
    } else {
      await boss.edit(id, [
        { edit: 'addSlide', where: 'end', layout: 'Title Only', title: 'Income' },
        { edit: 'addSlide', where: 'end', layout: 'Title Only', title: 'Expenses' },
      ])
    }
    const prior = await version()
    if (type === 'document')
      await mia.edit(id, [{ edit: 'insertBreak', kind: 'section', where: { before: 'paragraph 2' } }])
    else await mia.edit(id, [{ edit: 'moveSlides', slides: ['Slide 2'], where: 'start' }])
    const current = await version()
    expect(current).toBe(prior + 1)
    const { page } = await site.as(boss, '/files/' + id, { width: 1360, height: 870 })
    const open = async (index: number, target: number) => {
      await page.getByRole('button', { name: 'History', exact: true }).click()
      await page
        .getByRole('complementary', { name: 'History' })
        .getByRole('button', { name: /^More for/ })
        .nth(index)
        .click()
      await page.getByRole('menuitem', { name: 'Go back to this version' }).waitFor()
      const item = page.getByRole('menuitem', { name: 'Preview this version' })
      expect(await item.count()).toBe(1)
      await item.click()
      const panel = page.getByRole('complementary', {
        name: (type === 'document' ? 'Document' : 'Deck') + ' version ' + target,
      })
      await panel.getByRole('button', { name: 'Restore this version' }).waitFor()
      return panel
    }
    const panel = await open(1, prior)
    const saved = await panel.innerText()
    expect(await version()).toBe(current)
    await panel.getByRole('button', { name: 'Restore this version' }).click()
    await page.getByRole('heading', { name: 'Go back to version ' + prior + '?' }).waitFor()
    await page.getByRole('button', { name: 'Go back', exact: true }).click()
    await until(version, current + 1)
    await page.reload()
    const intervening = await open(1, current)
    const later = await intervening.innerText()
    await intervening.getByRole('button', { name: 'Back to the history' }).click()
    expect(await version()).toBe(current + 1)
    return { saved, later }
  } finally {
    await site.close()
  }
}
it('U10 previews Word sections before restoring and reopens the intervening section break [cap:DO-59]', async () => {
  const { saved, later } = await preview('document')
  expect(saved).toContain('section 1')
  expect(saved).not.toContain('section 2')
  expect(later).toContain('section 2')
}, 120000)
it('U10 previews PowerPoint slide order before restoring and reopens the intervening order [cap:SL-53]', async () => {
  const { saved, later } = await preview('deck')
  expect(saved).toMatch(/Income[\s\S]*Expenses/)
  expect(later).toMatch(/Expenses[\s\S]*Income/)
}, 120000)
