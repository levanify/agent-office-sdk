import { readdirSync, readFileSync } from 'node:fs'
import { expect, it } from 'vitest'
import { doc } from '../public.ts'

const own = new URL('./', import.meta.url),
  shared = new URL('../../../draw/src/editor/chart-panel/', import.meta.url),
  all = [own, shared].flatMap((folder) =>
    readdirSync(folder)
      .filter((name) => /\.tsx?$/.test(name) && !name.endsWith('.test.ts'))
      .map((name) => ({ name, text: readFileSync(new URL(name, folder), 'utf8') })),
  )
const makers = new Set(['raw-edits.ts', 'chart-edits.ts']),
  made = all
    .filter((f) => makers.has(f.name))
    .map((f) => f.text)
    .join('\n')
const declarations = made
  .split(/^export const /m)
  .map((text) => /^(\w+) = \([\s\S]*?\): RawEdit =>\s*(?:said\(\s*|\(\{\s*edit:\s*)'(\w+)'/.exec(text))
const maker = (edit: string): string | undefined => declarations.find((match) => match?.[2] === edit)?.[1]
const reasons: ReadonlyMap<string, string> = new Map([
  [
    'rename',
    'The name of a file stands in the top line of the workspace, beside the other files, and is changed there',
  ],
])
it('W01 every edit of a document has a control, or a reason why there is none', () => {
  const without = doc.edits
    .map((e) => e.name)
    .filter((name) => {
      const by = maker(name)
      return (
        !reasons.has(name) &&
        (by === undefined || !all.some((f) => !makers.has(f.name) && new RegExp(`\\b${by}\\(`).test(f.text)))
      )
    })
  expect(without).toEqual([])
})
it('W01 a reason is given only for edits that exist and have no control', () => {
  for (const name of reasons.keys()) expect(doc.edits.some((e) => e.name === name)).toBe(true)
})

it('W01 connects formatted text and chart builders to their own edit names [cap:DO-10]', () => {
  expect(maker('setText')).toBe('setText')
  expect(maker('setTextStyle')).toBe('setTextStyle')
  expect(maker('setChartData')).toBe('setChartData')
  expect(maker('chartFromCells')).toBeUndefined()
  expect(maker('unknownEdit')).toBeUndefined()
})
