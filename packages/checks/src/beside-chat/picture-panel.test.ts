import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { sent } from '../server/changed-in-office.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn, listIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D10 replaces a cropped bitmap in the editor and preserves all four edges in the agent view through undo and redo [cap:SL-19] [cap:CMD-DECK-REPLACE-PICTURE]', async () => {
  const site = await Site.open({})
  try {
    const { boss, shared } = await site.found(),
      mcp = overMcp(await agentOf(boss), site.address)
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Photos', in: shared })),
      picture = 'Slide 1/Photo'
    const upload = await sent(
      boss,
      'wide.png',
      Buffer.from(
        'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEUlEQVR42mP4z8AARwzIHAA30QP93lYYrgAAAABJRU5ErkJggg==',
        'base64',
      ),
    )
    const crop = { left: 0.25, right: 0.125, top: 0.125, bottom: 0.375 }
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      {
        edit: 'addPicture',
        at: 'Slide 1',
        name: 'Photo',
        upload,
        description: 'First',
        position: { x: 40, y: 20, width: 160 },
      },
      { edit: 'cropPicture', picture, ...crop },
    ])
    const geometry = Schema.Struct({
      picture: Schema.Struct({
        crop: Schema.Struct({ left: Schema.Finite, right: Schema.Finite, top: Schema.Finite, bottom: Schema.Finite }),
        frame: Schema.Struct({ x: Schema.Finite, y: Schema.Finite, width: Schema.Finite, height: Schema.Finite }),
      }),
    })
    const inspect = async () =>
      listIn(await mcp.do('fetch', { id, what: 'object', place: picture }), 'objects', geometry)[0]?.picture
    const { page, problems } = await site.as(boss, '/files/' + id + '?place=' + encodeURIComponent(picture))
    await page
      .getByRole('button', { name: /^Format \(/ })
      .first()
      .click({ timeout: 12000 })
    const left = page.getByLabel(/^Off the left\s*%$/)
    expect(await left.inputValue({ timeout: 8000 })).toBe('25')
    const first = { crop, frame: { x: 80, y: 30, width: 100, height: 40 } },
      second = { crop, frame: { x: 105, y: 30, width: 50, height: 40 } }
    expect(await inspect()).toEqual(first)
    await page.getByRole('button', { name: 'Replace', exact: true }).click({ timeout: 5000 })
    const dialog = page.getByRole('dialog', { name: 'Replace the picture' })
    await dialog.getByLabel(/Choose a picture/).setInputFiles(
      {
        name: 'square.png',
        mimeType: 'image/png',
        buffer: Buffer.from(
          'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
          'base64',
        ),
      },
      { timeout: 8000 },
    )
    await until(inspect, second, 12)
    expect(await left.inputValue()).toBe('25')
    await page
      .getByRole('button', { name: /^Undo \(/ })
      .first()
      .click({ timeout: 8000 })
    await until(inspect, first, 12)
    await page
      .getByRole('button', { name: /^Redo \(/ })
      .first()
      .click({ timeout: 8000 })
    await until(inspect, second, 12)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
