import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { idIn, numberIn } from '../server/test-office.ts'
import { Site } from './site.ts'

it('U10 T14 downloads a document as ODT, RTF, HTML and DOC from the menu [cap:DO-69] [cap:DO-70] [cap:DO-71]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found(),
      id = idIn(await boss.do('create', { type: 'document', title: 'Report', in: shared }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Alpha' }] }])
    const before = numberIn(await boss.read(id)),
      { page, context } = await site.as(boss, '/files/' + id, { width: 1360, height: 880 }),
      open = page.getByRole('button', { name: 'Download', exact: true }),
      item = (name: string) => page.getByRole('menuitem', { name, exact: true })
    await open.click()
    await item('PDF').waitFor()
    const names = ['Word 97–2003 (DOC)', 'OpenDocument text (ODT)', 'Rich text (RTF)', 'Web page (HTML)']
    expect(await Promise.all(names.map((name) => item(name).count()))).toEqual([1, 1, 1, 1])
    await page.keyboard.press('Escape')
    const taken: string[] = []
    for (const name of names) {
      await open.click()
      await item(name).click()
      const question = page.getByRole('dialog')
      await question.getByText('Layout is approximate').or(question.getByText('without page layout')).waitFor()
      const agree = question.getByRole('button', { name: 'Download it anyway', exact: true }),
        [download] = await Promise.all([page.waitForEvent('download'), agree.click()]),
        start = (await readFile(await download.path())).toString('latin1', 0, 4)
      taken.push(`${download.suggestedFilename()} ${start}`)
    }
    expect(taken).toEqual([
      'Report.doc \u00d0\u00cf\u0011\u00e0',
      'Report.odt PK\u0003\u0004',
      'Report.rtf {\\rt',
      'Report.html <!DO',
    ])
    expect(numberIn(await boss.read(id))).toBe(before)
    await context.close()
  } finally {
    await site.close()
  }
}, 120000)
