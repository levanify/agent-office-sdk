import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W01 selects an inserted picture for resizing and changing text flow in the editor [cap:DO-37] [cap:DO-38]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'New picture' }))
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 })
    const agent = await agentOf(boss)
    await page.getByRole('button', { name: 'Insert', exact: true }).click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: 'Picture', exact: true }).click()
    await page
      .getByRole('dialog')
      .locator('input[type=file]')
      .setInputFiles({
        name: 'Panel.png',
        mimeType: 'image/png',
        buffer: Buffer.from(
          'iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg==',
          'base64',
        ),
      })
    const size = page.getByRole('region', { name: 'Size', exact: true })
    await Promise.all([
      until(async () => JSON.stringify(await boss.read(id)), expect.stringContaining('Panel'), 8),
      size.waitFor({ state: 'visible', timeout: 8000 }),
    ])
    expect(await size.count()).toBe(1)
    const inspect = async () => {
      const items = Schema.decodeUnknownSync(
        Schema.Struct({
          objects: Schema.Array(
            Schema.Struct({
              documentPicture: Schema.optional(
                Schema.Struct({
                  width: Schema.Finite,
                  height: Schema.Finite,
                  wrap: Schema.String,
                  rotation: Schema.Finite,
                  crop: Schema.Struct({ left: Schema.Finite }),
                }),
              ),
            }),
          ),
        }),
      )(await agent.read(id, { what: 'object', place: 'picture 1' }))
      return items.objects.find((i) => i.documentPicture !== undefined)?.documentPicture
    }
    const width = size.getByLabel(/^Width/)
    await width.fill('120')
    await width.press('Enter')
    await until(async () => (await inspect())?.width, 120, 8)
    const wrap = page.getByRole('combobox', { name: 'Text wrapping', exact: true })
    await wrap.selectOption('square', { timeout: 8000 })
    await until(async () => (await inspect())?.wrap, 'square', 8)
    const left = page.getByRole('region', { name: 'Cut off, in percent' }).getByLabel(/^Left/)
    await left.fill('25')
    await left.press('Enter')
    await until(async () => (await inspect())?.width, 90, 8)
    await size.getByRole('button', { name: 'Turn right' }).click()
    await until(async () => (await inspect())?.rotation, 90, 8)
    await wrap.selectOption('topBottom', { timeout: 8000 })
    await until(async () => (await inspect())?.wrap, 'topBottom', 8)
    await page.reload()
    await page.getByRole('textbox', { name: 'Document' }).waitFor({ timeout: 8000 })
    expect(await inspect()).toMatchObject({
      width: 90,
      height: 60,
      wrap: 'topBottom',
      rotation: 90,
      crop: { left: 0.25 },
    })
  } finally {
    await site.close()
  }
}, 180_000)
