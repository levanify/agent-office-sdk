import { readFile } from 'node:fs/promises'
import { isRefusal } from '@office/core'
import { loadFonts, shelfContext, type Instruction } from '@office/draw'
import { expect, it } from 'vitest'
import { documents, openSnapshot } from '../public.ts'
import { PageSource } from './page-source.ts'

const fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url)))
function draft(label: string) {
  const file = documents.create(label, { context: shelfContext })
  const edit = file.edit([{ edit: 'insertBlocks', where: 'end', blocks: Array.from({ length: 150 }, (_, i) => ({ paragraph: label + i })) }])
  if (isRefusal(edit)) throw new Error(edit.message)
  const saved = file.save()
  if (isRefusal(saved)) throw new Error(saved.message)
  return openSnapshot(saved)
}
const text = (items: readonly Instruction[]): string => items.map((i): string => 'inside' in i ? text(i.inside) : i.kind === 'glyphs' ? i.text : '').join('')
it('W08 never displays the previous file in an unfinished continuous region when the editor reopens [cap:DO-23]', () => {
  const first = draft('Earlier'), second = draft('Later')
  expect(first.version).toBe(second.version)
  for (const width of [240, undefined]) {
    const view = new PageSource(fonts), before = view.pages(first, undefined, 0, undefined, width)
    view.whole()
    expect(before.count).toBeGreaterThan(1)
    expect(text(before.page(1)?.instructions ?? [])).toContain('Earlier')
    const now = view.pages(second, undefined, 0, undefined, width)
    expect(text(now.page(1)?.instructions ?? [])).not.toContain('Earlier')
    expect(view.done).toBe(false)
    view.whole()
    expect(text(now.page(1)?.instructions ?? [])).toContain('Later')
    expect(text(before.page(1)?.instructions ?? [])).toContain('Earlier')
  }
})
