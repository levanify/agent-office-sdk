import { readFile } from 'node:fs/promises'
import { boards, vector, type BoardEdit } from '@office/board'
import { loadFonts } from '@office/draw'
import { everyElement, readXml, textOf, textOfBytes } from '@office/ooxml'
import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { good, idIn, listIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

const top = { edit: 'addFrame', x: 0, y: 0, width: 240, height: 180, label: 'Plan', clip: true } satisfies BoardEdit
const renamed = 'Goals < now & later'
const style = {
  preset: 'diamond',
  fill: '#ffffff',
  colour: '#214263',
  size: 18,
  bold: true,
  italic: true,
  degrees: 0,
} as const
async function exported(label: string) {
  const fonts = await loadFonts((file) => readFile(new URL('../../../draw/fonts/' + file, import.meta.url)))
  let counter = 0
  const session = boards.create('Reference', {
    context: () => ({
      ids: { next: () => String(++counter) },
      author: 'u_1',
      now: '2026-04-01T00:00:00Z',
      linked: () => undefined,
      upload: () => undefined,
    }),
  })
  good(session.edit([top, { edit: 'styleFrame', id: 'b_1', ...style }, { edit: 'renameFrame', id: 'b_1', label }]))
  const reopened = good(
    boards.open(good(session.save()), {
      context: () => {
        throw Error('Cannot edit the exported copy')
      },
    }),
  )
  const drawing = good(vector(reopened.reader, { x: 0, y: 0, width: top.width, height: top.height }, fonts))
  return [...everyElement(readXml(textOfBytes(drawing.bytes)))]
    .filter((e) => e.name === 'text')
    .map((e) => [
      textOf(e),
      e.attributes['x'],
      e.attributes['y'],
      e.attributes['font-family'],
      e.attributes['font-size'],
      e.attributes['font-weight'],
      e.attributes['font-style'],
      e.attributes['fill'],
    ])
}

it('U02 A01 centers a Board label in the diamond and keeps the saved SVG wrapping at high zoom [cap:BO-08] [cap:BO-11]', async () => {
  const current = await ownList()
  const edits = Object.fromEntries(
    ['addFrame', 'styleFrame', 'renameFrame', 'moveFrame'].map((name) => ['edit board ' + name, '2026-12-21']),
  )
  const site = await Site.open({
    boardFrames: true,
    announced: { ...current, announced: { ...current.announced, ...edits } },
  })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'board', title: 'Labels', in: shared }))
    await boss.edit(id, [{ ...top, label: 'Below' }, top])
    const [base, shape] = listIn(await boss.read(id, { what: 'object' }), 'objects', z.object({ id: z.string() }))
    if (!base || !shape) throw Error('Missing Board shapes')
    const { page, problems } = await site.as(boss, '/files/' + id + '?place=' + shape.id, { width: 1600, height: 1100 })
    const hit = (name: string) => page.getByRole('button', { name, exact: true })
    const input = (name: string) => page.getByLabel(name, { exact: true })
    const choose = () => input('Choose a frame').inputValue()
    const revision = (n: number) => until(async () => (await boss.read(id))['revision'], n)
    await until(choose, shape.id)
    await hit('Style').click()
    await input('Frame shape').selectOption('diamond')
    await input('Frame text color').fill(style.colour)
    await input('Frame text size').fill(String(style.size))
    for (const name of ['Bold', 'Italic']) await page.getByRole('checkbox', { name, exact: true }).check()
    await hit('Apply style').click()
    await revision(2)
    const face = await hit('Plan').boundingBox()
    if (!face) throw Error('Missing selected shape')
    await page.mouse.click(face.x + 5, face.y + 5)
    await until(choose, base.id)
    await page.mouse.click(face.x + face.width / 2, face.y + face.height / 2)
    await until(choose, shape.id)
    const label = await hit('Plan').getByText('Plan', { exact: true }).boundingBox()
    if (!label) throw Error('Missing label')
    expect(Math.abs(label.x + label.width / 2 - face.x - face.width / 2)).toBeLessThan(2)
    expect(Math.abs(label.y + label.height / 2 - face.y - face.height / 2)).toBeLessThan(8)
    for (let step = 0; step < 5; step++) await hit('Zoom in').click()
    expect((await hit('Plan').boundingBox())?.width).toBeGreaterThan(700)
    await input('Frame label').fill(renamed)
    await hit('Apply frame').click()
    await revision(3)
    const rendered = () =>
      hit(renamed)
        .locator('text')
        .evaluateAll((lines) =>
          lines.map((line) => [
            line.textContent,
            ...['x', 'y', 'font-family', 'font-size', 'font-weight', 'font-style', 'fill'].map((key) =>
              line.getAttribute(key),
            ),
          ]),
        )
    const expected = await exported(renamed)
    expect(expected.length).toBeGreaterThan(1)
    expect(await rendered()).toEqual(expected)
    await hit('Undo').click()
    await revision(4)
    await hit('Plan').waitFor()
    await hit('Redo').click()
    await revision(5)
    await until(rendered, expected)
    await page.reload()
    await until(rendered, expected)
    expect((await hit(renamed).boundingBox())?.width).toEqual(top.width)
    expect(problems.filter((error) => !error.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
