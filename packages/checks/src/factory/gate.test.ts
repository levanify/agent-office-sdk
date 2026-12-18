import { mkdir, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { must } from '../../factory/closed/programs.ts'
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
    const said = refusals(await judged({ ...goodFix, 'packages/sheet/src/model/count.ts': "export const count: number = 'one'\n", 'packages/sheet/src/model/upper.ts': "export const upper = (text: string): string => text.toLocaleUpperCase('en')\n" }))
    expect(said).toContain('count.ts')
    expect(said).toContain('upper.ts')
  }, limit)

  it('M09 wants a case, one entry in the record, and a repair', async () => {
    const said: string[] = []
    for (const files of [{ [average]: averageFixed, ...entryFile() }, { [average]: averageFixed, [cases]: averageCase }, { [cases]: averageCase, ...entryFile() }]) said.push(refusals(await judged(files)))
    expect(said.map((words) => /No failing case|exactly one new file|repairs nothing/.exec(words)?.[0])).toEqual(['No failing case', 'exactly one new file', 'repairs nothing'])
  }, limit)

  it('M04 asks a person about access, about a second package and about a case that changed, also when everything passes', async () => {
    const verdict = await judged({ ...goodFix, 'packages/server/src/access/roles.ts': "export const mayOpen = (role: string): boolean => role !== ''\n", [cases]: averageCase.replace('[1, 2, 3])).toBe(2)', '[1, 2, 9])).toBe(4)') }), asked = questions(verdict)
    expect([verdict.answer, refusals(verdict)]).toEqual(['needs a person', ''])
    expect(asked).toContain('sign-in, access, sharing or approvals')
    expect(asked).toContain('reaches 2 packages')
    expect(asked).toContain('changes a case that was there')
  }, limit)
  it('M04 refuses a link, which could lead out of the copy', async () => {
    const folder = join(small.folder, '.local/agent')
    await mkdir(folder, { recursive: true })
    await must('sh', ['-c', `git archive HEAD | tar -x -C ${folder} && ln -s /etc/hosts ${folder}/packages/sheet/src/model/hosts.ts`], { in: small.folder })
    expect(refusals(await judge({ repository: small.folder, base: 'HEAD', change: folder, report, database: false }))).toContain('hosts.ts is a link')
  }, limit)

  it('M05 refuses a serious mistake, and one whose prevention prevents nothing, until a type refuses the old mistake', async () => {
    const prevention = { by: 'types', how: 'Cells without a value have a kind of their own', oldMistake: { file: 'packages/sheet/src/model/old-mistake.ts', code: "import type { Cell } from './cells.ts'\nexport const sum = (cells: readonly Cell[]): number => cells.reduce<number>((all, cell) => all + (cell ?? 0), 0)\n" } } as const
    const kindOfCell = "export interface Empty { readonly kind: 'empty' }\nexport type Cell = number | Empty | null\nexport const filled = (cells: readonly Cell[]): readonly number[] => cells.filter((cell) => typeof cell === 'number')\n"
    const serious = { report: { ...report, serious: 'a wrong number' } as const }, files = { ...goodFix, ...entryFile({ prevention }) }
    expect(refusals(await judged(goodFix, serious))).toContain('accepted only together with')
    expect(refusals(await judged(files, serious))).toContain('nothing refuses it')
    const prevented = await judged({ ...files, 'packages/sheet/src/model/cells.ts': kindOfCell }, serious)
    expect([refusals(prevented), only(questions(prevented))]).toEqual(['', ''])
  }, limit)
  it('M05 refuses the second mistake of a kind, looked up at the moment of judging', async () => {
    const change = await small.change(goodFix)
    await small.put({ 'packages/checks/factory/mistakes/entries/an-earlier-one.json': JSON.stringify(entry) })
    const verdict = await judge({ repository: small.folder, base: 'HEAD', change, report, database: false, workers: 1 })
    await small.put({ 'packages/checks/factory/mistakes/entries/an-earlier-one.json': undefined })
    expect(refusals(verdict)).toContain('the second mistake of the kind "mixed-up-values"')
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
