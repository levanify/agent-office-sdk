import { readFile } from 'node:fs/promises'
import { readDeck, shapesOn } from '@office/deck'
import { faultsOfFile } from '@office/ooxml'
import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { idIn, listIn } from '../server/test-office.ts'
import { Site } from './site.ts'

it('U02 A02 downloads selected Board frames as PowerPoint with a warning before clipped content becomes a picture [cap:BO-49]', async () => {
  const current = await ownList()
  const announced = Object.fromEntries(
    ['addFrame', 'reparentFrame'].map((name) => ['edit board ' + name, '2026-12-21']),
  )
  const site = await Site.open({
    boardFrames: true,
    announced: { ...current, announced: { ...current.announced, ...announced } },
  })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'board', title: 'Journey', in: shared }))
    const root = { edit: 'addFrame', x: 0, y: 0, width: 320, height: 240, label: 'Plan', clip: true }
    await boss.edit(id, [
      root,
      { ...root, x: 280, y: 45, width: 80, height: 40, label: 'Cut' },
      { ...root, x: 400, label: 'Next' },
    ])
    const [a, b] = listIn(await boss.read(id, { what: 'object' }), 'objects', z.object({ id: z.string() }))
    if (!a || !b) throw Error('Missing frames')
    await boss.edit(id, [{ edit: 'reparentFrame', id: b.id, parent: a.id }])
    const { page, problems } = await site.as(boss, '/files/' + id + '?place=' + a.id, { width: 1440, height: 900 })
    await page.getByLabel('Choose a frame', { exact: true }).waitFor()
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    expect(await button('PowerPoint').count()).toBe(1)
    await button('PowerPoint').click()
    const scale = page.getByLabel('Slide points per Board unit')
    await scale.fill('0')
    expect(await button('Prepare slides').isEnabled()).toBe(false)
    await scale.fill('1')
    await button('Prepare slides').click()
    await page.getByText(/is a picture to preserve clipping/).waitFor()
    const receive = page.waitForEvent('download')
    await button('Download PowerPoint').click()
    const file = await receive
    expect(file.suggestedFilename()).toBe('Journey.pptx')
    const bytes = await readFile(await file.path())
    expect(faultsOfFile(bytes)).toEqual([])
    const { deck } = readDeck(bytes, 'Journey')
    expect(deck.slides.map((s) => shapesOn(deck.tree(s.path)).map((shape) => shape.kind))).toEqual([
      ['group', 'shape', 'picture'],
    ])
    await button('PowerPoint').click()
    await page.getByLabel('All visible root frames').check()
    await button('Prepare slides').click()
    await page.getByText(/is a picture to preserve clipping/).waitFor()
    const both = page.waitForEvent('download')
    await button('Download PowerPoint').click()
    expect(readDeck(await readFile(await (await both).path()), 'Both').deck.slides.length).toBe(2)
    expect(problems.filter((p) => !p.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
