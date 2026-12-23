import { expect, it } from 'vitest'
import { agentOf, idIn, joins, type Caller } from '../server/test-office.ts'
import { Site } from './site.ts'

const announced = { announced: { 'edit deck addSlide': '2026-12-20' }, able: {} }

it('D12 P11 U10 offers a movie of a deck to an editor in the browser, not to a viewer, and tells an agent no [cap:SL-65]', async () => {
  const site = await Site.open({ announced })
  try {
    const team = await site.found(),
      { boss, shared } = team
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Launch', in: shared }))
    await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    const offered = async (who: Caller) => {
      const { page } = await site.as(who, '/files/' + id, { width: 1440, height: 900 })
      await page.getByRole('button', { name: 'Present', exact: true }).waitFor({ timeout: 8000 })
      const format = page.getByRole('button', { name: /^Format \(/ })
      if ((await format.count()) > 0) {
        await format.click({ timeout: 8000 })
        await page.getByRole('region', { name: 'Slide show', exact: true }).waitFor({ timeout: 8000 })
      }
      return { buttons: await page.getByRole('button').allInnerTexts(), said: await page.locator('body').innerText() }
    }
    const editor = await offered(boss)
    expect(editor.buttons).toContain('Save as a movie')
    expect(editor.said).toContain('The movie is made in this browser. An agent cannot make one.')
    expect((await offered(await joins(site.office, team, 'vera', 'viewer'))).buttons).not.toContain('Save as a movie')
    const agent = await agentOf(boss)
    for (const format of ['mp4', 'movie'])
      expect(await agent.send('download', { id, format })).toMatchObject({ refused: 'invalid' })
  } finally {
    await site.close()
  }
}, 120000)
