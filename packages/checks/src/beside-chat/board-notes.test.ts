import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { idIn, joins, listIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('U02 A02 resizes a Board note, edits multiline text and recolors selected notes in one undo [cap:BO-13]', async () => {
  const current = await ownList()
  const names = ['addFrame', 'renameFrame', 'styleFrame', 'moveFrame']
  const edits = Object.fromEntries(names.map((name) => ['edit board ' + name, '2026-12-21']))
  const site = await Site.open({
    boardFrames: true,
    announced: { ...current, announced: { ...current.announced, ...edits } },
  })
  try {
    const team = await site.found(),
      { boss, shared } = team
    const viewer = await joins(site.office, team, 'reader', 'viewer')
    const id = idIn(await boss.do('create', { type: 'board', title: 'Ideas', in: shared }))
    const frame = { edit: 'addFrame', x: 0, y: 0, width: 225, height: 140, label: 'One', clip: true }
    await boss.edit(id, [frame, { ...frame, x: 300, label: 'Two' }])
    const read = async () =>
      listIn(
        await viewer.read(id, { what: 'object' }),
        'objects',
        z.object({
          id: z.string(),
          text: z.string(),
          frame: z.object({
            width: z.number(),
            height: z.number(),
            noteOwner: z.string().optional(),
            style: z.object({ fill: z.string(), bold: z.boolean() }).optional(),
          }),
        }),
      )
    const [first, second] = await read()
    if (!first || !second) throw Error('Missing notes')
    const style = {
      edit: 'styleFrame',
      preset: 'note',
      size: 16,
      fill: '#ffff88',
      colour: '#224466',
      bold: false,
      italic: false,
    }
    await boss.edit(id, [
      { ...style, id: first.id },
      { ...style, id: second.id, bold: true, fill: '#aaffee' },
    ])
    const { page, problems } = await site.as(boss, '/files/' + id + '?place=' + first.id, { width: 1500, height: 1020 })
    const label = (name: string) => page.getByLabel(name, { exact: true })
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const revision = (n: number) => until(async () => (await viewer.read(id))['revision'], n)
    await button('Style').click()
    expect(await label('Note width').count()).toBe(1)
    await label('Note width').fill('104')
    await label('Note height').fill('160')
    await label('Note attribution').selectOption('self')
    await button('Apply style').click()
    await revision(3)
    const updated = (await read())[0]
    expect(updated?.frame).toMatchObject({ width: 104, height: 160 })
    expect(updated?.frame.noteOwner).toBeDefined()
    const body = 'First line\nA longer second line'
    await label('Frame label').fill(body)
    await button('Apply frame').click()
    await revision(4)
    expect((await read())[0]?.text).toBe(body)
    const text = page.locator('.ao-board-frame[aria-pressed="true"] text')
    expect(await text.count()).toBeGreaterThan(2)
    const before = await read()
    await button('Style').click()
    await label('Frame fill').fill('#ffbbcc')
    await label('Also recolor').selectOption(second.id)
    await button('Apply style').click()
    await revision(5)
    const both = await read()
    expect(both.map((n) => n.frame.style?.fill)).toEqual(['#ffbbcc', '#ffbbcc'])
    expect(both[1]?.frame).toMatchObject({ width: 225, height: 140, style: { bold: true } })
    expect(both[0]?.frame.noteOwner).toEqual(updated?.frame.noteOwner)
    await button('Undo').click()
    await revision(6)
    expect(await read()).toEqual(before)
    await button('Redo').click()
    await revision(7)
    await page.reload()
    await button('Style').waitFor()
    expect(await read()).toEqual(both)
    const secondView = await site.as(viewer, '/files/' + id + '?place=' + first.id)
    await secondView.page.getByLabel('Frame label', { exact: true }).waitFor()
    expect(await secondView.page.getByRole('button', { name: 'Style', exact: true }).count()).toBe(0)
    expect([...problems, ...secondView.problems].filter((e) => !e.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
