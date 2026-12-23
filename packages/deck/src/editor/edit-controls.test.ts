import { readdirSync, readFileSync } from 'node:fs'
import { expect, it } from 'vitest'
import { deck } from '../public.ts'
import { editsWithoutControl } from './edits-without-control.data.ts'

const here = import.meta.dirname,
  shared = `${here}/../../../draw/src/editor/chart-panel`,
  read = (path: string): string => readFileSync(path, 'utf8'),
  isMaker = (name: string): boolean => /^(raw|chart)-edits/.test(name)
const names = [here, shared].flatMap((folder) =>
  readdirSync(folder)
    .filter((name) => /\.tsx?$/.test(name) && !/\.(test|data)\.ts$/.test(name))
    .map((name) => ({ name, path: `${folder}/${name}` })),
)
const sources = names.filter((f) => !isMaker(f.name)).map((f) => read(f.path)),
  raw = names
    .filter((f) => isMaker(f.name))
    .map((f) => read(f.path))
    .join('\n')

it('D12 every edit of a deck has a control, or a reason why there is none', () => {
  const reasons = new Set(Object.keys(editsWithoutControl)),
    isMade = (name: string): boolean =>
      raw.includes(`edit: '${name}'`) &&
      sources.some((text) => new RegExp(`(?<!\\w|(?<!\\.\\.)\\.)${name}\\(`).test(text))
  expect(deck.edits.map((e) => e.name).filter((name) => isMade(name) === reasons.has(name))).toEqual([])
  expect([...reasons].filter((name) => !deck.edits.some((e) => e.name === name))).toEqual([])
})
