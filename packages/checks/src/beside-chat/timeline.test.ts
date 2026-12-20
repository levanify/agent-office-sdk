import { readDeck, shapesOn, timelineOf } from '@office/deck'
import { at, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D12 preserves pasted activity dates while moving the timeline window and replots the exported rows over MCP [cap:TC15]', async () => {
  const announced = Object.fromEntries(['addSlide', 'addShape'].map((name) => ['edit deck ' + name, '2026-12-20']))
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found(), auth = await agentOf(boss)
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Launch', in: shared }))
    await overHttp(auth, site.address).caller.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    const shapes = async () => {
      const { deck } = readDeck(await given(boss, id), 'Launch')
      return shapesOn(deck.tree(deck.slides[0]?.path ?? ''))
    }
    const visible = async () => (await shapes()).filter((s) => s.name.startsWith('Release / item ')).map((s) => textOf(at(s.element, 'p:txBody')))
    const { page } = await site.as(boss, `/files/${id}`)
    await page.getByRole('button', { name: 'Chart', exact: true }).first().click({ timeout: 8000 })
    const dialog = page.getByRole('dialog', { name: 'Add a chart' }), kind = dialog.getByLabel('Kind')
    await kind.waitFor({ timeout: 8000 })
    expect(await kind.locator('option').allTextContents()).toContain('Project timeline')
    await kind.selectOption('timeline')
    await dialog.getByLabel('Group name').fill('Release')
    const from = dialog.getByLabel('Window start'), to = dialog.getByLabel('Window end'), tasks = dialog.getByLabel('Activities', { exact: true })
    const add = dialog.getByRole('button', { name: 'Add', exact: true }), anchors = dialog.getByLabel('Named dates')
    const lines = 'Row\tID\tLabel\tShape\tStart\tEnd\nBuild\ta\tDraft\tbar\t2028-02-01\t@ship\nBuild\tb\tShip\tmilestone\t@ship\t\nCheck\tc\tReview\tarrow\t2028-03-02\t2028-03-08'
    await from.fill('2028-02-01')
    await to.fill('2028-02-29')
    await dialog.getByLabel('Calendar scale').selectOption('month')
    await dialog.getByLabel('Locale').fill('fr')
    await dialog.getByLabel('Today').fill('2028-02-12')
    await anchors.fill('')
    await tasks.fill(lines)
    expect(await add.isDisabled()).toBe(true)
    await anchors.fill('ship,2028-02-30')
    expect(await add.isDisabled()).toBe(true)
    await anchors.fill('ship,2028-02-29')
    for (const bad of [lines.replace('Review', ''), lines.replace('Check\tc', 'Check\ta'), lines.replace('arrow', 'unknown')]) {
      await tasks.fill(bad)
      expect(await add.isDisabled()).toBe(true)
    }
    await tasks.fill(lines)
    expect(await dialog.getByRole('status').textContent()).toContain('2 of 3')
    await to.fill('2028-03-31')
    await from.fill('2028-03-01')
    expect(await dialog.getByRole('status').textContent()).toContain('1 of 3')
    await kind.selectOption('mekko')
    await kind.selectOption('timeline')
    expect(await tasks.inputValue()).toBe(lines)
    expect(await anchors.inputValue()).toBe('ship,2028-02-29')
    await from.fill('2028-02-01')
    await to.fill('2028-02-29')
    await add.click({ timeout: 5000 })
    await until(visible, ['Draft', 'Ship'], 12)
    const drawn = await shapes(), group = drawn.find((s) => s.name === 'Release')
    if (group === undefined) throw new Error('Missing timeline group')
    const source = timelineOf(group.element)
    expect(source?.rows.map((r) => r.items.map((item) => item.id))).toEqual([['a', 'b'], ['c']])
    expect(source?.today).toBe('2028-02-12')
    expect(textOf(at(drawn.find((s) => s.name === 'Release / period 1')?.element, 'p:txBody'))).toBe('févr 2028')
    await page.getByRole('button', { name: /^Undo \(/ }).first().click({ timeout: 8000 })
    await until(visible, [], 12)
    await page.getByRole('button', { name: /^Redo \(/ }).first().click({ timeout: 8000 })
    await until(visible, ['Draft', 'Ship'], 12)
    await overMcp(auth, site.address).edit(id, [{ edit: 'addShape', slide: 'Slide 1', name: 'March', kind: 'timeline', position: { x: 20, y: 10, width: 420, height: 90 }, timeline: { ...source, start: '2028-03-01', end: '2028-03-31' } }])
    const march = (await shapes()).filter((s) => s.name.startsWith('March / item '))
    expect(march.map((s) => textOf(at(s.element, 'p:txBody')))).toEqual(['Review'])
    expect(await visible()).toEqual(['Draft', 'Ship'])
  } finally { await site.close() }
}, 90_000)
