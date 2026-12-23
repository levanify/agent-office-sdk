import { Buffer } from 'node:buffer'
import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { mixedPdf } from '../server/mixed-pdf.cases.ts'
import { idIn, listIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('U02 A07 places a rotated PDF page on a new Board and keeps its backdrop and coordinates after reopen [cap:BO-50]', async () => {
  const current = await ownList()
  const edits = Object.fromEntries(
    ['addFrame', 'renameFrame', 'reparentFrame', 'lockFrame', 'insertPicture'].map((name) => [
      'edit board ' + name,
      '2026-12-21',
    ]),
  )
  const site = await Site.open({
    boardFrames: true,
    announced: { ...current, announced: { ...current.announced, ...edits } },
  })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'board', title: 'Launch', in: shared }))
    const { page, problems } = await site.as(boss, '/files/' + id, { width: 1450, height: 950 })
    const label = (name: string) => page.getByLabel(name, { exact: true })
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    await button('Add frame').waitFor()
    expect(await button('Import pages').count()).toBe(1)
    await button('Import pages').click()
    await label('Board name').fill('Import review')
    await label('PDF or PowerPoint file').setInputFiles({
      name: 'Poster.pdf',
      mimeType: 'application/pdf',
      buffer: Buffer.from(mixedPdf()),
    })
    await label('Page or slide').fill('1')
    await label('Import mode').selectOption('backdrop')
    await label('Board X').fill('-420')
    await label('Board Y').fill('190')
    await label('Scale').fill('2')
    await button('Add placement').click()
    await button('Create Board').click()
    await button('Open imported Board').waitFor()
    expect(await page.getByText(/locked.*backdrop/i).count()).toBeGreaterThan(0)
    await button('Open imported Board').click()
    await until(() => page.getByRole('option', { name: 'PDF page 1', exact: true }).count(), 1)
    const [entry] = listIn(
      await boss.do('search', { type: 'board', query: 'Import review' }),
      'results',
      z.object({ id: z.string() }),
    )
    if (!entry) throw Error('No imported Board')
    expect((await boss.read(entry.id, { what: 'object' }))['objects']).toMatchObject([
      { frame: { x: -420, y: 190, width: 140, height: 360, locked: true, picture: { type: 'image/png' } } },
    ])
    await page.reload()
    await page.getByRole('option', { name: 'PDF page 1', exact: true }).waitFor({ state: 'attached' })
    expect(await boss.lines(id)).toEqual([])
    expect(problems.filter((problem) => !problem.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
