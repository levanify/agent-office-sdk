import { expect, it } from 'vitest'
import { idIn, joins, numberIn } from '../server/test-office.ts'
import { Site } from './site.ts'

it('U10 keeps a paginated Word preview on the saved revision after a collaborator edits [cap:DO-59]', async () => {
  const site = await Site.open()
  try {
    const team = await site.found()
    const { boss, shared } = team
    const mia = await joins(site.office, team, 'mia', 'editor')
    const id = idIn(await boss.do('create', { type: 'document', title: 'Handbook', in: shared }))
    const headings = Array.from({ length: 105 }, (_, i) => ({ paragraph: 'Topic ' + (i + 1), named: 'Heading 1' }))
    const edit = async (label: string) =>
      numberIn(
        await mia.edit(id, [
          { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: label, named: 'Heading 1' }] },
        ]),
      )
    const prior = numberIn(await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: headings }]))
    await edit('Later heading')
    const { page } = await site.as(boss, '/files/' + id, { width: 1360, height: 870 })
    await page.getByRole('button', { name: 'History', exact: true }).click()
    await page
      .getByRole('complementary', { name: 'History' })
      .getByRole('button', { name: /^More for/ })
      .nth(1)
      .click()
    await page.getByRole('menuitem', { name: 'Preview this version' }).click()
    const panel = page.getByRole('complementary', { name: 'Document version ' + prior })
    await panel
      .getByText(/Topic 1 \(/)
      .first()
      .waitFor()
    expect(await panel.locator('dt').count()).toBe(100)
    const newest = await edit('Concurrent heading')
    await panel.getByRole('button', { name: 'Next entries' }).click()
    await panel.getByText('Topic 105', { exact: true }).waitFor()
    expect(await panel.innerText()).not.toMatch(/Later heading|Concurrent heading/)
    await panel.getByRole('button', { name: 'Previous entries' }).click()
    await panel
      .getByText(/Topic 1 \(/)
      .first()
      .waitFor()
    expect(await panel.innerText()).not.toContain('Topic 105')
    await panel.getByRole('button', { name: 'Restore this version' }).click()
    await page.getByRole('heading', { name: 'The file has changed while you were looking' }).waitFor()
    expect(await page.getByRole('button', { name: 'Go back', exact: true }).count()).toBe(0)
    await page.getByRole('button', { name: 'See what changed' }).click()
    await page
      .getByRole('complementary', { name: 'What changed' })
      .getByText(/Concurrent heading/)
      .first()
      .waitFor()
    expect(numberIn(await boss.read(id, { what: 'outline' }))).toBe(newest)
  } finally {
    await site.close()
  }
}, 120000)
