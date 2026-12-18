import { mkdir, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { judge, type Asked } from '../../factory/gate/judge.ts'
import type { Verdict } from '../../factory/gate/findings.ts'
import type { Report } from '../../factory/reports/form.ts'
import { averageCase, averageFixed, entry, entryFile, goodFix } from './fixes.ts'
import { SmallRepository } from './small-repository.ts'

const report: Report = { id: 'averages', sender: 'person', did: 'I took the average of 2, an empty cell and 4', expected: 'It should be 3', happened: 'It shows 2', crashed: false, serious: null, file: null, fromOutside: false, lookedAt: true }
const refusals = ({ findings }: Verdict): string => findings.filter((f) => f.weight === 'refuse').map((f) => f.says).join('\n'), questions = ({ findings }: Verdict): string => findings.filter((f) => f.weight === 'person').map((f) => f.says).join('\n')
const average = 'packages/sheet/src/model/average.ts', cases = 'packages/sheet/src/model/average.test.ts', limit = 600_000

describe('the gate that a fix has to pass', () => {
  let small: SmallRepository
  beforeAll(async () => { small = await SmallRepository.make() }, limit)
  afterAll(() => small.remove())
  const judged = async (files: Readonly<Record<string, string | undefined>>, more: Partial<Asked> = {}): Promise<Verdict> => judge({ repository: small.folder, base: 'HEAD', change: await small.change(files), report, database: false, workers: 1, ...more })
  const only = (text: string): string => text.split('\n').filter((line) => !line.startsWith('There was no database')).join('\n')

  it('M01 accepts a case that failed for the reason given and passes now, when nothing else broke', async () => {
    const verdict = await judged(goodFix)
    expect([refusals(verdict), only(questions(verdict))]).toEqual(['', ''])
    expect(verdict.findings.map((f) => f.says).join('\n')).toContain('expected 2 to be 3')
  }, limit)
  it('M01 refuses a fix that breaks what passed before, and names it', async () => {
    const verdict = await judged({ ...goodFix, 'packages/sheet/src/model/cells.ts': 'export type Cell = number | null\nexport const filled = (cells: readonly Cell[]): readonly number[] => cells.flatMap((cell) => (cell === null || cell < 0 ? [] : [cell]))\n' })
    expect(refusals(verdict)).toContain('largest.test.ts > N05 finds the largest, also beside empty cells')
  }, limit)
  it('M01 refuses new problems from the types and from lint', async () => {
    const wrongType = await judged({ ...goodFix, 'packages/sheet/src/model/count.ts': "export const count: number = 'one'\n" }), forbidden = await judged({ ...goodFix, 'packages/sheet/src/model/upper.ts': "export const upper = (text: string): string => text.toLocaleUpperCase('en')\n" })
    expect(refusals(wrongType)).toContain('count.ts')
    expect(refusals(forbidden)).toContain('upper.ts')
  }, limit)

  it('M09 takes a crash, a missing file, a case without a comparison and another reason for no proof', async () => {
    const withCase = (text: string, more: Readonly<Record<string, string>> = {}): Promise<Verdict> => judged({ ...goodFix, [cases]: averageCase.replace('expect(average([2, null, 4])).toBe(3)', text), ...more })
    const crash = await withCase('expect(JSON.parse(average([2, null, 4]) === 3 ? "1" : "{")).toBe(1)'), thrown = await withCase('expect(() => { if (average([2, null, 4]) !== 3) throw new Error("expected 2 to be 3") }).not.toThrow()')
    const missing = await judged({ ...goodFix, [cases]: averageCase.replace("import { average } from './average.ts'", "import { average } from './average.ts'\nimport { right } from './right.ts'").replace('.toBe(3)', '.toBe(right)'), 'packages/sheet/src/model/right.ts': 'export const right = 3\n' })
    const nothing = await withCase('average([2, null, 4])'), another = await judged({ ...goodFix, ...entryFile({ case: { ...entry.case, failedWith: 'expected null to be 3' } }) })
    expect(refusals(crash)).toContain('a crash proves nothing')
    expect(refusals(thrown)).toContain('does not speak of a crash')
    expect(refusals(missing)).toContain('could not run there')
    expect(refusals(nothing)).toContain('passes there already')
    expect(refusals(another)).toContain('another reason')
  }, limit)
  it('M09 wants a case, one entry in the record, and a repair', async () => {
    const said = await Promise.all([{ [average]: averageFixed, ...entryFile() }, { [average]: averageFixed, [cases]: averageCase }, { [cases]: averageCase, ...entryFile() }].map((files) => judged(files)))
    expect(said.map((verdict) => verdict.answer)).toEqual(['refused', 'refused', 'refused'])
    expect(said.map((verdict) => /No failing case|exactly one new file|repairs nothing/.exec(refusals(verdict))?.[0])).toEqual(['No failing case', 'exactly one new file', 'repairs nothing'])
  }, limit)

  it('M04 stops for a person when a spec, a lint rule, a library or the factory changes, and runs nothing', async () => {
    for (const path of ['docs/specs.md', 'packages/checks/lint/rules.mjs', 'exceptions.json', 'package.json', 'vitest.config.ts', 'packages/checks/factory/gate/judge.ts', 'packages/checks/run/lint.mjs', 'packages/sheet/src/calculator/maths-cases.data.ts']) {
      const verdict = await judged({ [path]: 'another\n' })
      expect([path, verdict.answer, questions(verdict).includes(`${path} is protected`), verdict.findings.some((f) => f.says === 'Nothing was run')]).toEqual([path, 'needs a person', true, true])
    }
  }, limit)
  it('M04 refuses code together with what judges it', async () => {
    expect(refusals(await judged({ ...goodFix, 'docs/specs.md': 'An average counts empty cells.\n' }))).toContain('Hand in two changes')
  }, limit)
  it('M04 asks a person about access, about a second package and about a case that changed, also when everything passes', async () => {
    const access = await judged({ ...goodFix, 'packages/server/src/access/roles.ts': "export const mayOpen = (role: string): boolean => role !== ''\n" }), two = await judged({ ...goodFix, 'packages/doc/src/model/words.ts': 'export const words = (text: string): number => text.split(/ +/).length\n' })
    const other = await judged({ ...goodFix, [cases]: averageCase.replace('[1, 2, 3])).toBe(2)', '[1, 2, 9])).toBe(4)') })
    expect([access.answer, two.answer, other.answer]).toEqual(['needs a person', 'needs a person', 'needs a person'])
    expect(questions(access)).toContain('sign-in, access, sharing or approvals')
    expect(questions(two)).toContain('reaches 3 packages')
    expect(questions(other)).toContain('changes a case that was there')
  }, limit)
  it('M04 refuses a link, which could lead out of the copy', async () => {
    const folder = join(small.folder, '.local/agent')
    await mkdir(folder, { recursive: true })
    const { run } = await import('../../factory/closed/programs.ts')
    await run('sh', ['-c', `git archive HEAD | tar -x -C ${folder} && ln -s /etc/hosts ${folder}/packages/sheet/src/model/hosts.ts`], { in: small.folder })
    const verdict = await judge({ repository: small.folder, base: 'HEAD', change: folder, report, database: false })
    expect(refusals(verdict)).toContain('hosts.ts is a link')
  }, limit)

  it('M05 refuses the second mistake of a kind, and a serious one, until a type refuses the old mistake', async () => {
    const wrong = { by: 'types', how: 'Cells without a value have a kind of their own', oldMistake: { file: 'packages/sheet/src/model/old-mistake.ts', code: "import type { Cell } from './cells.ts'\nexport const sum = (cells: readonly Cell[]): number => cells.reduce<number>((all, cell) => all + (cell ?? 0), 0)\n" } } as const
    const kindOfCell = "export interface Empty { readonly kind: 'empty' }\nexport type Cell = number | Empty | null\nexport const filled = (cells: readonly Cell[]): readonly number[] => cells.filter((cell) => typeof cell === 'number')\n"
    const serious = await judged(goodFix, { report: { ...report, serious: 'a wrong number' } })
    await small.put(entryFile())
    const second = await judged({ ...goodFix, ...entryFile(), 'packages/checks/factory/mistakes/entries/second.json': JSON.stringify(entry), 'packages/checks/factory/mistakes/entries/empty-cells-in-averages.json': undefined })
    await small.put(entryFile())
    const idle = await judged({ ...goodFix, ...entryFile({ prevention: wrong }) })
    await small.put(entryFile())
    const prevented = await judged({ ...goodFix, ...entryFile({ prevention: wrong }), 'packages/sheet/src/model/cells.ts': kindOfCell })
    expect(refusals(serious)).toContain('accepted only together with')
    expect(refusals(second)).toContain('the second mistake')
    expect(refusals(idle)).toContain('nothing refuses it')
    expect([refusals(prevented), only(questions(prevented))]).toEqual(['', ''])
  }, limit)
  it('M05 takes a lint rule as a second change, tries it with the first, and asks a person', async () => {
    const prevention = { by: 'lint', how: 'Empty cells are never counted as zero by hand', oldMistake: { file: 'packages/sheet/src/model/old-mistake.ts', code: 'export const sum = (cells: readonly (number | null)[]): number => cells.reduce<number>((all, cell) => all + (cell ?? 0), 0)\n' } } as const
    const rule = await small.change({ 'packages/checks/lint/rules.mjs': "export const forbidden = ['toLocaleUpperCase', 'cell ?? 0']\n" }), files = { ...goodFix, ...entryFile({ prevention }) }, serious = { report: { ...report, serious: 'a wrong number' } as const }
    const alone = await judged(files, serious), together = await judged(files, { ...serious, rule }), unrepaired = await judged({ ...files, 'packages/sheet/src/model/total.ts': "import type { Cell } from './cells.ts'\nexport const total = (cells: readonly Cell[]): number => cells.reduce<number>((all, cell) => all + (cell ?? 0), 0)\n" }, { ...serious, rule })
    expect(refusals(alone)).toContain('a change of its own')
    expect([together.answer, refusals(together)]).toEqual(['needs a person', ''])
    expect(refusals(unrepaired)).toContain('Repair the old places')
  }, limit)

  it('M08 runs the check with licensed models in the closed place, and repeats none of its words', async () => {
    await small.put({ 'test-files/model.txt': 'a licensed model' })
    await writeFile(join(small.folder, '.git-exclude'), 'node_modules\n.git-exclude\ntest-files\n')
    const verdict = await judged(goodFix, { models: join(small.folder, 'test-files') })
    expect(verdict.findings.map((f) => f.says).join('\n')).toContain('models.mjs passes on your models')
    expect(refusals(verdict)).toBe('')
  }, limit)
})
