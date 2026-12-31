import { readdir, readFile } from 'node:fs/promises'
import { runInNewContext } from 'node:vm'
import { describe, expect, it } from 'vitest'
import { Result, Schema } from 'effect'
import { readAs } from '@office/core'

const packages = ['core', 'ooxml', 'draw', 'sheet', 'doc', 'deck', 'server', 'react'],
  readsOnlyOurOwnWords: ReadonlySet<string> = new Set(['sheet/calculator/call.ts']),
  length = 12_000,
  mostMilliseconds = 25
const literal = /(?<=(?:^|[(=,:[!&|?]|return|=>)\s*)\/(?![/*])((?:\\.|\[(?:\\.|[^\]\\])*\]|[^/\\[])+)\/([dgimsuy]*)/g
const usual = [
  'a',
  '0',
  ' ',
  '"',
  "'",
  '[',
  ']',
  '(',
  '{',
  '<',
  '.',
  ',',
  '-',
  '_',
  '%',
  '=',
  '\\',
  '/',
  '&',
  '\n',
  '!',
  '*',
  '?',
  'a ',
  '0,',
  '0.',
  '<a',
  "''",
  '[a]',
  '1:1',
  '$',
]
interface Pattern {
  readonly source: string
  readonly flags: string
  readonly at: string
}
function isPattern(source: string, flags: string): boolean {
  try {
    return new RegExp(source, flags).source !== ''
  } catch (problem) {
    if (problem instanceof SyntaxError) return false
    throw problem
  }
}
async function patterns(): Promise<readonly Pattern[]> {
  const found = new Map<string, Pattern>()
  for (const name of packages) {
    const folder = new URL(`../../../${name}/src/`, import.meta.url)
    for (const file of (await readdir(folder, { recursive: true })).filter(
      (f) => /\.tsx?$/.test(f) && !f.includes('.test.'),
    )) {
      for (const line of (await readFile(new URL(file, folder), 'utf8')).split('\n'))
        for (const [whole, source = '', flags = ''] of line.matchAll(literal))
          if (
            /[+*]|\{\d+,/.test(source) &&
            !readsOnlyOurOwnWords.has(`${name}/${file}`) &&
            !found.has(whole) &&
            isPattern(source, flags)
          )
            found.set(whole, { source, flags, at: `${name}/${file}` })
    }
  }
  return [...found.values()]
}
const longest = 5_000,
  RanTooLong = Schema.Struct({ code: Schema.Literal('ERR_SCRIPT_EXECUTION_TIMEOUT') })
function took({ source, flags }: Pattern, text: string): number {
  const started = process.threadCpuUsage()
  try {
    runInNewContext('text.replace(new RegExp(source, flags), "")', { source, flags, text }, { timeout: longest })
  } catch (error) {
    const its = Result.getOrUndefined(readAs(RanTooLong, error))
    if (its?.code === 'ERR_SCRIPT_EXECUTION_TIMEOUT') return longest
    throw error
  }
  const { user, system } = process.threadCpuUsage(started)
  return (user + system) / 1_000
}
const wordsIn = (source: string): readonly string[] =>
  source
    .replace(/\\[dwsSWDbB]/g, ' ')
    .replace(/[\\()[\]{}?*+|^$.:=<>!]/g, ' ')
    .split(/\s+/)
    .filter((w) => w !== '')
    .slice(0, 8)
describe('patterns that read texts of others', () => {
  it('V11 has no pattern that a long text of one kind makes slow', async () => {
    const all = await patterns(),
      slow: string[] = []
    expect(all.length).toBeGreaterThan(300)
    for (const pattern of all)
      for (const piece of [...usual, ...wordsIn(pattern.source)]) {
        const text = `${piece.repeat(Math.ceil(length / piece.length))}\u0001`,
          longer = text.repeat(4).replaceAll('\u0001', piece) + '\u0001'
        if (
          [0, 1, 2, 3].every(() => took(pattern, text) > mostMilliseconds) &&
          [0, 1, 2].every(() => took(pattern, longer) > mostMilliseconds * 8)
        ) {
          slow.push(`${pattern.at} /${pattern.source.slice(0, 120)}/ ${JSON.stringify(piece)}`)
          break
        }
      }
    expect(slow).toEqual([])
  }, 1_200_000)
})
