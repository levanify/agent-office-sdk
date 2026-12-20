import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext, type Instruction } from '@office/draw'
import { expect, it } from 'vitest'
import { documents } from '../public.ts'

function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const strokes = (items: readonly Instruction[]): readonly string[] => items.flatMap((item) => item.kind === 'path' && item.stroke !== undefined ? [item.stroke.colour] : 'inside' in item ? strokes(item.inside) : [])
it('W04 closes and reopens equal paragraph borders on opposite sides of a forced page break [cap:DO-05]', async () => {
  const fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url)))
  const file = documents.create('Framed pages', { context: shelfContext })
  const frame = { lineAbove: { colour: '#103050' }, lineBelow: { colour: '#601020' }, lineBetween: { colour: '#206010' } }
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'First', style: frame }, { paragraph: 'Second', style: { ...frame, startOnNewPage: true } }] }]))
  const pages = done(file.pages(fonts))
  expect(pages.count).toBe(2)
  for (const n of [0, 1]) expect(strokes(pages.page(n)?.instructions ?? [])).toEqual(['#103050', '#601020'])
  done(file.edit([{ edit: 'setParagraphStyle', at: 'paragraph 2', style: { startOnNewPage: false } }]))
  expect(strokes(done(file.pages(fonts)).page(0)?.instructions ?? [])).toEqual(['#103050', '#206010', '#601020'])
})
