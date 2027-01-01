import { scheduler } from 'node:timers/promises'
import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { sheetWith } from '../server/changed-in-office.ts'
import { agentOf, idIn, type Caller } from '../server/test-office.ts'
import { announcedExcept } from './announced-except.ts'
import { cellsOf, toCell, until } from './hands.ts'
import { Site } from './site.ts'

const Paragraph = Schema.Struct({
  objects: Schema.TupleWithRest(Schema.Tuple([Schema.Struct({ id: Schema.String, text: Schema.String })]), [
    Schema.Unknown,
  ]),
})
const paragraph = async (agent: Caller, id: string, place: string) =>
  Schema.decodeUnknownSync(Paragraph)(await agent.read(id, { what: 'object', place })).objects[0]
const objectsOf = async (agent: Caller, id: string, place: string) =>
  Schema.decodeUnknownSync(Schema.Struct({ objects: Schema.Array(Schema.Unknown) }))(
    await agent.read(id, { what: 'object', place }),
  ).objects
async function heardLate(page: Page): Promise<(by: number) => void> {
  let late = 0
  await page.routeWebSocket(/.*/, (socket) => {
    const server = socket.connectToServer()
    let before: Promise<unknown> = Promise.resolve()
    socket.onMessage((message) => {
      server.send(message)
    })
    server.onMessage((message) => {
      before = Promise.all([before, scheduler.wait(late)]).then(() => {
        socket.send(message)
      })
    })
  })
  return (by) => {
    late = by
  }
}
async function standAt(page: Page, id: string, block: string, caret: number): Promise<void> {
  await page.goto(new URL(`/files/${id}?place=${block}`, page.url()).href)
  await page.locator('textarea:focus').waitFor()
  await page.getByRole('status').filter({ hasText: /Saved/ }).waitFor()
  await page.keyboard.press('Home')
  for (let n = 0; n < caret; n++) await page.keyboard.press('ArrowRight')
}

it('L01 L05 keeps refused words until the person has typed them again, copied them or agreed to lose them [cap:DO-01] [cap:DO-63]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found(),
      agent = await agentOf(boss),
      ways = ['again', 'copy', 'reload'] as const,
      id = idIn(await boss.do('create', { type: 'document', title: 'Typing', in: shared }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: ways.map(() => ({ paragraph: 'one two' })) }])
    const blocks = await Promise.all(ways.map(async (_, i) => (await paragraph(agent, id, `paragraph ${i + 1}`)).id)),
      { page } = await site.as(boss, '/', { width: 1600, height: 980 }),
      late = await heardLate(page),
      question = page.getByRole('dialog', { name: 'That text could not be saved' }),
      refused = async (block: string) => {
        late(0)
        await standAt(page, id, block, 0)
        for (let n = 0; n < 3; n++) await page.keyboard.press('Shift+ArrowRight')
        late(1500)
        await agent.edit(id, [{ edit: 'setText', at: block, text: 'three', part: { find: 'one' } }])
        await page.keyboard.type('mine')
        await question.waitFor()
        late(0)
        expect(await question.locator('.ao-kept-text').textContent()).toBe('mine')
      },
      words = (block: string) => async () => (await paragraph(agent, id, block)).text,
      [again = '', copy = '', reload = ''] = blocks

    await refused(again)
    await question.getByRole('button', { name: 'Type it again' }).click()
    await until(words(again), 'minethree two', 20)

    await refused(copy)
    await question.getByRole('button', { name: 'Copy the words' }).click()
    await question.waitFor({ state: 'hidden' })
    await page.keyboard.press('End')
    await page.keyboard.press('ControlOrMeta+v')
    await until(words(copy), 'three twomine', 20)

    await refused(reload)
    const warnings: string[] = []
    page.on('dialog', (warning) => {
      warnings.push(warning.type())
      void warning.dismiss()
    })
    await page.evaluate(() => {
      location.reload()
    })
    await until(() => Promise.resolve(warnings), ['beforeunload'], 10)
    expect(await question.locator('.ao-kept-text').textContent()).toBe('mine')
    await question.getByRole('button', { name: 'Type it again' }).click()
    await until(words(reload), 'minethree two', 20)
  } finally {
    await site.close()
  }
}, 240_000)
it('D03 L05 keeps the whole word that a person types on a slide over a word that an agent has just changed', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found(),
      agent = await agentOf(boss),
      id = idIn(await boss.do('create', { type: 'deck', title: 'Typing', in: shared }))
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      {
        edit: 'addShape',
        slide: 'Slide 1',
        kind: 'rect',
        name: 'One',
        text: 'one two',
        position: { x: 40, y: 60, width: 400, height: 200 },
      },
    ])
    const { page } = await site.as(boss, '/', { width: 1600, height: 980 }),
      late = await heardLate(page),
      question = page.getByRole('dialog', { name: 'That text could not be saved' })
    await page.goto(new URL(`/files/${id}`, page.url()).href)
    await page.getByRole('listbox', { name: 'Slides' }).getByRole('option', { name: 'Slide 1', exact: true }).click()
    await page
      .locator('.ao-slide-scroll')
      .first()
      .click({ position: { x: 5, y: 5 } })
    await page.keyboard.press('Tab')
    await page.keyboard.press('F2')
    await page.keyboard.press('Home')
    for (let n = 0; n < 3; n++) await page.keyboard.press('Shift+ArrowRight')
    late(1500)
    await agent.edit(id, [{ edit: 'setText', at: 'Slide 1/One', text: 'three two' }])
    await page.keyboard.type('mine')
    await until(() => page.locator('textarea.ao-writing-field').inputValue(), 'three two', 20)
    await page.keyboard.press('Escape')
    await question.waitFor()
    expect(await question.locator('.ao-kept-text').textContent()).toBe('mine')
    expect(
      Schema.decodeUnknownSync(giving(Schema.Struct({ text: Schema.String }).fields))(
        (await objectsOf(agent, id, 'Slide 1/One'))[0],
      ).text,
    ).toBe('three two')
  } finally {
    await site.close()
  }
}, 120_000)

it('S02 L05 keeps the whole text that a person types in a cell that an agent has just changed', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found(),
      agent = await agentOf(boss),
      id = await sheetWith(boss, 'Typing', [['one two']], shared),
      { page } = await site.as(boss, '/', { width: 1600, height: 980 }),
      late = await heardLate(page),
      question = page.getByRole('dialog', { name: 'Somebody else changed this meanwhile' })
    await page.goto(new URL(`/files/${id}`, page.url()).href)
    await toCell(page, 'A1')
    late(1500)
    await agent.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['three two']] }])
    await page.keyboard.type('mine two')
    await page.keyboard.press('Enter')
    await question.waitFor()
    late(0)
    expect(await question.locator('.ao-kept-text').textContent()).toBe('mine two')
    await question.getByRole('button', { name: 'Type it again' }).click()
    await page.keyboard.press('Enter')
    await until(() => cellsOf(boss, id, 'Sheet1!A1'), [['mine two']], 20)
  } finally {
    await site.close()
  }
}, 120_000)

it('L05 stays in the dialog until an inserted date is answered, so that the next word stands behind it [cap:DO-51]', async () => {
  const site = await Site.open({ announced: await announcedExcept() })
  try {
    const { boss, shared } = await site.found(),
      agent = await agentOf(boss),
      id = idIn(await boss.do('create', { type: 'document', title: 'Typing', in: shared }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'one two' }] }])
    const { page } = await site.as(boss, '/', { width: 1600, height: 980 }),
      dialog = page.getByRole('dialog'),
      block = (await paragraph(agent, id, 'paragraph 1')).id
    await standAt(page, id, block, 4)
    await page.route(/\/edit$/, async (route) => {
      await scheduler.wait(2500)
      await route.continue()
    })
    await page.getByRole('button', { name: 'Insert', exact: true }).click()
    await page.getByRole('menuitem', { name: 'Word fields' }).click()
    await dialog.getByRole('button', { name: 'Add date' }).click()
    for (let n = 0; n < 3; n++) await page.keyboard.press('Escape')
    await until(() => dialog.isVisible(), true, 1)
    await page.keyboard.type('lost')
    expect(await dialog.isVisible()).toBe(true)
    await dialog.waitFor({ state: 'detached' })
    await page.keyboard.type(' word')
    await until(
      async () => (await paragraph(agent, id, block)).text.replace(/\d{4}-\d\d-\d\d/, 'DATE'),
      'one twoDATE word',
      20,
    )
  } finally {
    await site.close()
  }
}, 120_000)
