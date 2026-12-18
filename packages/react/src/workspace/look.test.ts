import { readFile, readdir } from 'node:fs/promises'
import { describe, expect, it } from 'vitest'

const packages = new URL('../../../', import.meta.url)
const ownNames = (css: string): ReadonlySet<string> => new Set([...css.replace(/\/\*[\s\S]*?\*\//g, '').matchAll(/(?:^|[},])\s*\.(ao-[a-z0-9-]+)\s*(?=[{,])/g)].flatMap(([, name]) => name === undefined ? [] : [name]))

describe('the look of the panel and of the editors inside it', () => {
  it('P01 gives no name that an editor gives as well, because one would change the other', async () => {
    const ours = ownNames(await readFile(new URL('react/src/look.css', packages), 'utf8')), clashes: string[] = []
    for (const name of ['sheet', 'deck', 'doc']) {
      const folder = new URL(`${name}/src/`, packages)
      if (!(await readdir(folder)).includes('editor') || !(await readdir(new URL('editor/', folder))).includes('editor.css')) continue
      for (const theirs of ownNames(await readFile(new URL('editor/editor.css', folder), 'utf8'))) if (ours.has(theirs)) clashes.push(`${name}: ${theirs}`)
    }
    expect(ours.size).toBeGreaterThan(50)
    expect(clashes).toEqual([])
  })
})
