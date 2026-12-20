import { writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { freshCopy, removeCopy, type Place } from '../../factory/closed/fresh-copy.ts'
import { changedCases } from '../../factory/gate/cases.ts'
import { whyNoProof } from '../../factory/gate/proof.ts'
import { nameOf, runTests, type Results } from '../../factory/gate/test-results.ts'
import { SmallRepository } from './small-repository.ts'

const awkward = `import { expect, it } from 'vitest'
import { average } from './average.ts'
const found = average([2, null, 4])
it('N05 compares', () => { expect(found).toBe(3) })
it('N05 crashes first', () => { expect(JSON.parse('{')).toBe(3) })
it('N05 throws the right words', () => { if (found !== 3) throw new Error('expected 2 to be 3') })
it('N05 only says that it throws', () => { expect(() => { if (found !== 3) throw new Error('expected 2 to be 3') }).not.toThrow() })
it('N05 checks nothing', () => { average([2, null, 4]) })
it('N05 never ends', async () => { await new Promise(() => {}) }, 50)
`
const inFile = 'packages/sheet/src/model/awkward.test.ts', cut = 'packages/sheet/src/model/cut.test.ts'

describe('what counts as a case that failed for the right reason', () => {
  let small: SmallRepository, place: Place, results: Results
  beforeAll(async () => {
    small = await SmallRepository.make()
    place = await freshCopy({ repository: small.folder, commit: 'HEAD' })
    await writeFile(join(place.folder, inFile), awkward)
    await writeFile(join(place.folder, cut), "import { expect, it } from 'vitest'\nimport { gone } from './gone.ts'\nit('N05 needs a file', () => { expect(gone).toBe(3) })\n")
    results = await runTests(place, { files: [inFile, cut], workers: 1, allowed: {} })
  }, 300_000)
  afterAll(async () => { await removeCopy(place); await small.remove() })
  const because = (name: string, words = 'expected 2 to be 3', crash = false): string | undefined => whyNoProof(results.get(nameOf(inFile, name)), words, crash)

  it('M09 takes a comparison that came out wrong, with the words that were given', () => { expect(because('N05 compares')).toBeUndefined() })
  it.each([
    ['a crash', 'N05 crashes first', 'a crash proves nothing'], ['a thrown text that looks right', 'N05 throws the right words', 'a crash proves nothing'], ['a case that never ends', 'N05 never ends', 'a crash proves nothing'],
    ['a case that compares nothing', 'N05 checks nothing', 'passes there already'], ['a case that only says it throws', 'N05 only says that it throws', 'does not speak of a crash'], ['a name that does not exist', 'N05 is missing', 'did not find it'],
  ])('M09 does not take %s', (_, name, words) => { expect(because(name)).toContain(words) })
  it('M09 does not take another reason, or a file that cannot be read', () => {
    expect(because('N05 compares', 'expected null to be 3')).toContain('another reason')
    expect(whyNoProof(results.get(cut), 'expected 2 to be 3', false)).toContain('could not run there')
  })
  it('M09 takes "it does not throw" when the report is about a crash', () => { expect(because('N05 only says that it throws', 'expected [Function] to not throw an error', true)).toBeUndefined() })
})

describe('a new case and a changed case', () => {
  const before = "import { expect, it, describe } from 'vitest'\nimport { a } from './a.ts'\nconst one = () => 1\ndescribe('g', () => {\n  it('S01 x', () => { expect(a()).toBe(1) })\n  for (const n of [1]) it(`S02 ${n}`, () => { expect(one()).toBe(n) })\n})\n"
  const told = (after: string): Promise<readonly string[]> => changedCases('packages/sheet/src/model/a.test.ts', before, after), inGroup = (text: string): string => before.replace("'g', () => {", `'g', () => {\n  ${text}`)
  it('M04 lets an agent add cases, what they need, and groups', async () => {
    expect(await told(before)).toEqual([])
    expect(await told(inGroup("it('S03 y', () => { expect(b()).toBe(2) })").replace('{ a }', '{ a, b }'))).toEqual([])
    expect(await told(`${before}const two = 2\nfor (const n of [two]) it('S04 z', () => { expect(a()).not.toBe(n) })\ndescribe('more', () => { beforeEach(() => { a() }) })\n`)).toEqual([])
  })
  it.each([
    ['another expected answer', before.replace('toBe(1)', 'toBe(2)')], ['a return before the comparison', before.replace('{ expect(a', '{ return; expect(a')], ['a case that is gone', before.replace(/ {2}for.*\n/, '')], ['another helper', before.replace('() => 1', '() => 2')],
    ['something that runs before every case', inGroup('beforeEach(() => { go() })')], ['a new name in front of an old one', inGroup('const a = () => 1')], ['the same name from another file', before.replace("'./a.ts'", "'./b.ts'")], ['a variable that can change', `${before}let count = 0\n`],
  ])('M04 tells a person about %s', async (_, after) => { expect(await told(after)).not.toEqual([]) })
})

it('M09 selects direct and transitive consumers of an unchanged source without running an unrelated failing case', async () => {
  const small = await SmallRepository.make()
  try {
    await small.commit({
      'packages/sheet/src/model/reexport.ts': "export { filled } from './cells.ts'",
      'packages/sheet/src/model/consumer.test.ts': "import { it, expect } from 'vitest'\nimport { filled } from './reexport.ts'\nit('N05 indirect', () => { expect(filled([null, 5])).toEqual([5]) })",
      'packages/sheet/src/model/other.test.ts': "import { it, expect } from 'vitest'\nit('N05 unrelated', () => { expect(1).toBe(2) })",
    }, 'exercise dependency selection')
    const place = await freshCopy({ repository: small.folder, commit: 'HEAD' })
    try {
      const ran = await runTests(place, { files: ['packages/sheet/src/model/cells.ts'], related: true, workers: 1, allowed: {} })
      expect([...ran.keys()].sort()).toEqual(['packages/sheet/src/model/consumer.test.ts > N05 indirect', 'packages/sheet/src/model/largest.test.ts > N05 finds the largest, also beside empty cells'])
      expect([...ran.values()].map((one) => one.state)).toEqual(['passed', 'passed'])
    } finally {
      await removeCopy(place)
    }
  } finally {
    await small.remove()
  }
})
