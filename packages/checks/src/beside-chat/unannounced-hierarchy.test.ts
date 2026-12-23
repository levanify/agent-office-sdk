import { expect, it } from 'vitest'
import { agentOf, idIn } from '../server/test-office.ts'
import { announcedExcept } from './announced-except.ts'
import { Site } from './site.ts'

it('W01 leaves unannounced hierarchy creation disabled in the default editor [cap:DO-40]', async () => {
  const site = await Site.open({ announced: await announcedExcept('diagram') })
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Hierarchy controls' }))
    const { page } = await site.as(boss, '/files/' + id, { width: 1640, height: 980 })
    const agent = await agentOf(boss)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const limit = { timeout: 8000 }
    await button('Insert').click(limit)
    await page.getByRole('menuitem', { name: 'Picture', exact: true }).click(limit)
    const dialog = page.getByRole('dialog')
    await dialog.waitFor(limit)
    const create = dialog.getByRole('button', { name: 'Add hierarchy', exact: true })
    expect(await create.count()).toBe(1)
    expect(await create.isEnabled()).toBe(false)
    const listing = await agent.read(id, { what: 'edits' })
    expect(JSON.stringify(listing)).toContain('"drawing"')
    expect(JSON.stringify(listing)).not.toContain('"diagram"')
  } finally {
    await site.close()
  }
}, 180000)
