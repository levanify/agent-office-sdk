import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'

const packages = new URL('../../../', import.meta.url), editors = ['sheet', 'deck', 'doc']
const linesOf = async (file: string): Promise<readonly string[]> => (await readFile(new URL(file, packages), 'utf8')).split('\n').filter((line) => line !== '')
const look = await linesOf('draw/src/editor/look.css'), own = await Promise.all(editors.map((name) => linesOf(`${name}/src/editor/editor.css`)))
const namesIn = (text: string): readonly string[] => [...text.matchAll(/\.(ao-[a-z0-9-]+)/g)].map(([, name = '']) => name), selectorsOf = (line: string): readonly string[] => (line.startsWith('@') ? [] : (line.split('{')[0] ?? '').split(','))

it('U05 a style that two editors share stands once, in the look of all editors', () => {
  const all = [...look, ...own.flat()].map((line) => line.replaceAll(/\.ao-(?:deck|doc|sheet) (?=\.)/g, ''))
  expect(look.length).toBeGreaterThan(50)
  expect(all.filter((rule, i) => all.indexOf(rule) !== i)).toEqual([])
})
it('U05 an editor changes a shared style only inside itself, because every editor is on the page at once', () => {
  const shared = new Set(look.flatMap(namesIn))
  expect(own.flat().flatMap(selectorsOf).filter((selector) => { const names = namesIn(selector); return names.length > 0 && names.every((name) => shared.has(name)) })).toEqual([])
})
