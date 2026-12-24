import { picturePainter } from '@office/server'
import { expect, it } from 'vitest'
import { company, makePlace, numberIn, openOffice } from './test-office.ts'

const fonts = new URL('../../../draw/fonts/', import.meta.url)

it('T13 a picture names the version it was drawn from when an edit lands meanwhile [cap:WORK-K2]', async () => {
  const painter = await picturePainter(fonts),
    place = await makePlace()
  let whileDrawing: () => Promise<unknown> = async () => undefined
  const office = openOffice(place, {
    painter: {
      ...painter,
      picture: async (pages, index) => {
        const drawn = await painter.picture(pages, index)
        await whileDrawing()
        return drawn
      },
    },
  })
  try {
    const { boss } = await company(office, 'acme'),
      id = await boss.note('Notes', ['Line']),
      ask = { id, what: 'picture', place: 'L1' }
    const before = numberIn(await boss.do('fetch', { id, what: 'outline' }))
    whileDrawing = async () => {
      whileDrawing = async () => undefined
      await boss.edit(id, [{ edit: 'insertLine', after: 'start', line: { text: 'New' } }])
    }
    expect(numberIn(await boss.do('fetch', ask))).toBe(before)
    expect(numberIn(await boss.do('fetch', ask))).toBe(before + 1)
  } finally {
    await office.close()
    await place.drop()
  }
}, 120_000)
