import { expect, it } from 'vitest'
import { idIn, joins } from '../server/test-office.ts'
import { Site } from './site.ts'

it('E05 E01 draws the caret of another editor beside its word while others type before it [cap:DO-57]', async () => {
  const site = await Site.open()
  try {
    const acme = await site.found(),
      { boss, shared } = acme,
      mia = await joins(site.office, acme, 'mia', 'editor'),
      id = idIn(await boss.do('create', { type: 'document', title: 'Together', in: shared }))
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: ['Alpha', 'Bravo charlie'].map((paragraph) => ({ paragraph })) },
    ])
    const watching = await site.as(boss, '/files/' + id, { width: 1360, height: 880 }),
      writing = await site.as(mia, '/files/' + id, { width: 1360, height: 880 }),
      field = writing.page.getByRole('textbox', { name: 'Document', exact: true }),
      caret = watching.page.locator('.ao-other-caret'),
      place = async () => {
        const box = await caret.boundingBox()
        return { x: Math.round(box?.x ?? -1), y: Math.round(box?.y ?? -1) }
      }
    await watching.page.getByRole('textbox', { name: 'Document', exact: true }).waitFor()
    await field.focus()
    await field.press('ControlOrMeta+Home')
    await caret.waitFor()
    const top = await place()
    await field.press('ControlOrMeta+End')
    await expect.poll(async () => (await place()).y, { timeout: 8000 }).toBeGreaterThan(top.y + 10)
    expect(await caret.textContent()).toMatch(/^mia/i)
    await watching.page.bringToFront()
    const start = await place()
    await boss.edit(id, [{ edit: 'replaceText', find: 'Bravo', replacement: 'Before bravo' }])
    await expect.poll(async () => (await place()).x, { timeout: 8000 }).toBeGreaterThan(start.x + 20)
    const typed = await place()
    expect(typed.y).toBe(start.y)
    await boss.edit(id, [
      { edit: 'insertBlocks', where: { before: 'paragraph 2' }, blocks: [{ paragraph: 'Between' }] },
    ])
    await expect.poll(async () => (await place()).y, { timeout: 8000 }).toBeGreaterThan(start.y + 10)
    expect((await place()).x).toBe(typed.x)
    await writing.context.close()
    await caret.waitFor({ state: 'detached' })
    await watching.context.close()
  } finally {
    await site.close()
  }
}, 120000)
