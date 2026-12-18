import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'

const packages = new URL('../../../', import.meta.url), editors = ['sheet', 'deck', 'doc']
const rulesOf = async (file: string): Promise<readonly string[]> => (await readFile(new URL(file, packages), 'utf8')).split('\n').filter((line) => line !== '').map((line) => line.replaceAll(/\.ao-(?:deck|doc|sheet) (?=\.)/g, ''))

it('U05 a style that two editors share stands once, in the look of all editors', async () => {
  const look = await rulesOf('draw/src/editor/look.css'), own = await Promise.all(editors.map((name) => rulesOf(`${name}/src/editor/editor.css`))), all = [...look, ...own.flat()]
  expect(look.length).toBeGreaterThan(50)
  expect(all.filter((rule, i) => all.indexOf(rule) !== i)).toEqual([])
})
