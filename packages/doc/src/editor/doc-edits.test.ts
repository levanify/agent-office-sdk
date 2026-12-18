import { readdirSync, readFileSync } from 'node:fs'
import { expect, it } from 'vitest'
import { doc } from '../public.ts'

const folder = new URL('./', import.meta.url), all = readdirSync(folder).filter((name) => /\.tsx?$/.test(name) && !name.endsWith('.test.ts')).map((name) => ({ name, text: readFileSync(new URL(name, folder), 'utf8') }))
const maker = (edit: string): string | undefined => new RegExp(`export const (\\w+) = [^\\n]*said\\('${edit}'`).exec(all.find((f) => f.name === 'raw-edits.ts')?.text ?? '')?.[1]
const reasons: ReadonlyMap<string, string> = new Map([['rename', 'The name of a file stands in the top line of the workspace, beside the other files, and is changed there']])
it('W01 every edit of a document has a control, or a reason why there is none', () => {
  const without = doc.edits.map((e) => e.name).filter((name) => { const made = maker(name); return !reasons.has(name) && (made === undefined || !all.some((f) => f.name !== 'raw-edits.ts' && new RegExp(`\\b${made}\\(`).test(f.text))) })
  expect(without).toEqual([])
})
it('W01 a reason is given only for edits that exist and have no control', () => {
  for (const name of reasons.keys()) expect(doc.edits.some((e) => e.name === name)).toBe(true)
})
