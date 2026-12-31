import { expect, it } from 'vitest'
import { agentOf, idIn } from '../server/test-office.ts'
import { ChatApp } from './chat-app.ts'
import { Site } from './site.ts'

it('T23 keeps the text of a slide at the height it had when somebody changes it [cap:CHAT-EDIT]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Heights', in: shared }))
    const box = (name: string, anchor: string, x: number) => ({
      edit: 'addShape',
      slide: 'Slide 1',
      kind: 'rect',
      name,
      text: name,
      look: { textBox: { anchor } },
      position: { x, y: 100, width: 200, height: 200 },
    })
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      box('Top', 'top', 50),
      box('Middle', 'middle', 300),
      box('Bottom', 'bottom', 550),
    ])
    const chat = await ChatApp.connect(site, await agentOf(boss))
    try {
      const shown = await chat.show({ id })
      await shown.firstPicture()
      const heights: string[] = []
      for (const name of ['Top', 'Middle', 'Bottom']) {
        const spot = shown.view.getByRole('button', { name: new RegExp(`: ${name}$`) })
        await spot.click()
        await spot.click()
        const field = shown.view.getByRole('textbox', { name: /^New text for / })
        heights.push(await field.evaluate((one) => getComputedStyle(one).alignContent))
        await field.press('Escape')
      }
      expect(heights).toEqual(['normal', 'center', 'end'])
      expect(shown.problems).toEqual([])
      await shown.context.close()
    } finally {
      await chat.close()
    }
  } finally {
    await site.close()
  }
}, 120_000)
