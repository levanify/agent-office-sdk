import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, type Instruction } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'

let next = 0
const author = {
  context: () => ({
    now: '2026-12-23T09:00:00.000Z',
    author: 'local',
    ids: { next: () => 'local' + ++next },
    linked: () => undefined,
    upload: () => undefined,
  }),
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
interface Written {
  readonly text: string
  readonly degrees: number
}
function writtenIn(instructions: readonly Instruction[], degrees = 0): readonly Written[] {
  return instructions.flatMap((one): readonly Written[] => {
    if (one.kind === 'clip') return writtenIn(one.inside, degrees)
    if (one.kind === 'group') {
      const [across, down] = one.matrix
      return writtenIn(one.inside, degrees - Math.round((Math.atan2(down, across) * 180) / Math.PI))
    }
    return one.kind === 'glyphs' ? [{ text: one.text, degrees }] : []
  })
}

it('S07 S16 prints turned text at its angle and stacks letters [cap:SH-13]', async () => {
  const book = workbooks.create('Headings', author),
    fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['Flat', 'Rising', 'Upright', 'Falling', 'ABC']] }]))
  const turns = [
    ['B1', 45],
    ['C1', 90],
    ['D1', 180],
    ['E1', 255],
  ] as const
  done(book.edit(turns.map(([at, turn]) => ({ edit: 'setStyle', range: `Sheet1!${at}`, alignment: { turn } }))))
  const page = done(done(book.range('Sheet1!A1:E1')).pages(fonts)).page(0),
    written = writtenIn(page?.instructions ?? []),
    at = (text: string) => written.filter((one) => one.text === text).map((one) => one.degrees)
  expect([at('Flat'), at('Rising'), at('Upright'), at('Falling')]).toEqual([[0], [45], [90], [-90]])
  expect(['A', 'B', 'C'].map(at)).toEqual([[0], [0], [0]])
  expect(at('ABC')).toEqual([])
  book.dispose()
})
