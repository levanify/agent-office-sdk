import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { overHttp } from '../server/over-http.ts'
import { agentOf, idIn, listIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D06 changes the object that is chosen now after a panel was opened for another object [cap:SL-52] [cap:SL-37]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Chosen now', in: shared }))
    const box = (slide: string, name: string, x: number) => ({
      edit: 'addShape',
      slide,
      kind: 'rect',
      name,
      position: { x, y: 60, width: 160, height: 90 },
    })
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      box('Slide 1', 'One', 40),
      box('Slide 1', 'Two', 400),
      box('Slide 2', 'Three', 40),
    ])
    const comments = async () =>
      listIn(await boss.do('fetch', { id, what: 'comments' }), 'comments', Schema.Struct({ place: Schema.String })).map(
        (c) => c.place,
      )
    const { page } = await site.as(boss, '/files/' + id, { width: 1440, height: 900 })
    const strip = page.getByRole('listbox', { name: 'Slides' })
    const canvas = page.locator('.ao-slide-scroll').first()
    const chooseOn = async (slide: string, tabs: number) => {
      await strip.getByRole('option', { name: slide, exact: true }).click({ timeout: 12_000 })
      await canvas.click()
      for (let i = 0; i < tabs; i++) await page.keyboard.press('Tab')
    }
    const comment = async (on: string, text: string) => {
      await until(() => page.getByText(/^Comment on /).allInnerTexts(), ['Comment on ' + on], 8)
      await page.getByRole('textbox', { name: 'Write a comment', exact: true }).fill(text)
      await page.getByRole('button', { name: 'Comment', exact: true }).last().click()
    }
    await chooseOn('Slide 1', 1)
    await page.keyboard.press('ControlOrMeta+Alt+m')
    await comment('One', 'First')
    await until(comments, ['Slide 1/One'], 12)
    await chooseOn('Slide 1', 2)
    await comment('Two', 'Second')
    await until(async () => (await comments()).length, 2, 12)
    expect((await comments()).toSorted()).toEqual(['Slide 1/One', 'Slide 1/Two'])
  } finally {
    await site.close()
  }
}, 120_000)
it('D06 D04 changes the object on the copied slide, shows the action it has now and takes it off again [cap:SL-37] [cap:SL-27]', async () => {
  const names = ['addSlide', 'addShape', 'duplicateSlide', 'setNavigation', 'setShapePath']
  const announced = Object.fromEntries(names.map((name) => ['edit deck ' + name, '2026-12-20']))
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found(),
      http = overHttp(await agentOf(boss), site.address).caller
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Shown now', in: shared }))
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      {
        edit: 'addShape',
        slide: 'Slide 1',
        kind: 'rect',
        name: 'Step',
        position: { x: 40, y: 60, width: 160, height: 90 },
      },
      { edit: 'duplicateSlide', slide: 'Slide 1' },
    ])
    const content = async (place: string) => JSON.stringify(await http.read(id, { place }))
    const vertices = async (place: string) => {
      const found = listIn(
        await http.do('fetch', { id, what: 'object', place }),
        'objects',
        Schema.Struct({
          shapePath: Schema.Struct({
            contours: Schema.Array(Schema.Struct({ vertices: Schema.Array(Schema.Unknown) })),
          }),
        }),
      )
      return found[0]?.shapePath.contours[0]?.vertices.length
    }
    const { page } = await site.as(boss, '/files/' + id, { width: 1440, height: 900 })
    const strip = page.getByRole('listbox', { name: 'Slides' })
    const choose = async (slide: string) => {
      await strip.getByRole('option', { name: slide, exact: true }).click({ timeout: 12_000 })
      await page.locator('.ao-slide-scroll').first().click()
      await page.keyboard.press('Tab')
    }
    await choose('Slide 1')
    await page
      .getByRole('button', { name: /^Format \(/ })
      .first()
      .click()
    const action = page.getByRole('combobox', { name: 'On click', exact: true })
    await action.waitFor({ timeout: 8_000 })
    await choose('Slide 2')
    await action.waitFor({ timeout: 8_000 })
    await page.getByRole('button', { name: 'Insert vertex', exact: true }).click()
    await until(async () => [await vertices('Slide 1/Step'), await vertices('Slide 2/Step')], [4, 5], 12)
    await action.selectOption({ label: 'Return to previous slide' })
    await until(
      async () =>
        [await content('Slide 1/Step'), await content('Slide 2/Step')].map((s) => s.includes('"return":true')),
      [false, true],
      12,
    )
    await until(() => action.inputValue(), 'return', 8)
    await action.selectOption({ label: 'No slide action' })
    await until(async () => (await content('Slide 2/Step')).includes('"return":true'), false, 12)
    expect(await action.inputValue()).toBe('none')
  } finally {
    await site.close()
  }
}, 120_000)
