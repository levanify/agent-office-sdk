import { expect, it } from 'vitest'
import { groupOn } from '../server/shape-places.ts'
import { idIn, joins, listIn } from '../server/test-office.ts'
import { Schema } from 'effect'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('U10 comments on selected words, replies after a shape is regrouped and follows both threads after a reload [cap:SL-52]', async () => {
  const announced = Object.fromEntries(
    ['addSlide', 'addShape', 'groupShapes', 'setText', 'addComment', 'replyToComment'].map((name) => [
      'edit deck ' + name,
      '2026-12-20',
    ]),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const team = await site.found(),
      { boss, shared } = team
    const cole = await joins(site.office, team, 'cole', 'editor')
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Review', in: shared }))
    const box = (name: string, x: number) => ({
      edit: 'addShape',
      slide: 'Slide 1',
      kind: 'rect',
      name,
      position: { x, y: 300, width: 80, height: 60 },
    })
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Revenue grew' },
      box('One', 90),
      box('Two', 210),
      { edit: 'addComment', at: 'Slide 1/One', text: 'Bigger?' },
    ])
    const threads = async () =>
      listIn(
        await boss.do('fetch', { id, what: 'comments' }),
        'comments',
        Schema.Struct({ place: Schema.String, text: Schema.String }),
      )
        .map((c) => [c.place, c.text])
        .sort((a, b) => a.join().localeCompare(b.join()))
    const { page } = await site.as(cole, '/files/' + id, { width: 1440, height: 900 })
    const strip = page.getByRole('listbox', { name: 'Slides' })
    await strip.getByRole('option', { name: 'Slide 1', exact: true }).click({ timeout: 8000 })
    await strip.press('ArrowRight')
    await page.keyboard.press('Tab')
    await page.keyboard.press('Enter')
    await page.keyboard.press('End')
    for (let i = 0; i < 4; i++) await page.keyboard.press('Shift+ArrowLeft')
    await page.keyboard.press('ControlOrMeta+Alt+m')
    const field = page.getByRole('textbox', { name: 'Write a comment', exact: true })
    await field.fill('How much?')
    await page.getByRole('button', { name: 'Comment', exact: true }).last().click()
    await until(
      threads,
      [
        ['Slide 1/One', 'Bigger?'],
        ['Slide 1/Title 1 "grew"', 'How much?'],
      ],
      10,
    )
    await boss.edit(id, [{ edit: 'groupShapes', group: true, shapes: ['Slide 1/One', 'Slide 1/Two'] }])
    await boss.edit(id, [{ edit: 'groupShapes', group: false, shapes: [await groupOn(boss, id)] }])
    await boss.edit(id, [{ edit: 'groupShapes', group: true, shapes: ['Slide 1/One', 'Slide 1/Two'] }])
    const thread = page.getByRole('article').filter({ hasText: 'Bigger?' })
    await thread.getByRole('textbox', { name: 'Reply', exact: true }).fill('Yes')
    await thread.getByRole('button', { name: 'Reply', exact: true }).click()
    await until(
      threads,
      [
        ['Slide 1/One', 'Bigger?'],
        ['Slide 1/One', 'Yes'],
        ['Slide 1/Title 1 "grew"', 'How much?'],
      ],
      10,
    )
    await page.reload()
    await strip.waitFor()
    await page.keyboard.press('ControlOrMeta+Alt+m')
    const words = page.getByRole('article').filter({ hasText: 'How much?' })
    await until(async () => (await words.getByRole('button').first().innerText()).includes('grew'), true, 10)
    await boss.edit(id, [{ edit: 'setText', at: 'Slide 1/Title 1', text: 'Profit fell' }])
    await until(async () => (await words.getByRole('button').first().innerText()).includes('grew'), false, 10)
    expect(await words.getByRole('button').first().isEnabled()).toBe(true)
  } finally {
    await site.close()
  }
}, 120000)
