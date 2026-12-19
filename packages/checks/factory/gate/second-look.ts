import { copyFile, mkdir, readFile, writeFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { z } from 'zod'
import { letAgentWork } from '../closed/agent.ts'
import { commitAll, freshCopy, removeCopy, type Place } from '../closed/fresh-copy.ts'
import { readIfThere } from '../closed/if-there.ts'
import { prepare } from '../closed/prepare.ts'
import { must } from '../closed/programs.ts'
import type { Allowed } from '../closed/run-closed.ts'
import type { Report } from '../reports/form.ts'
import { readChange } from './change.ts'
import { judgedByItsCases } from './protected.data.ts'
import { runTests } from './test-results.ts'

const Why = z.string().trim().min(10).max(4_000)
const Said = z.strictObject({ found: z.enum(['nothing', 'a fault']), why: Why }).readonly()
export const Look = z.strictObject({ by: z.enum(['a person', 'an agent']), found: z.enum(['nothing', 'a fault that a case shows', 'a doubt', 'no answer']), why: z.string(), cases: z.array(z.string()).readonly() }).readonly()
export type Look = z.infer<typeof Look>
export interface Asked { readonly repository: string; readonly base: string; readonly patch: string; readonly report: Report }
export interface Opened { readonly changed: Place; readonly place: Place }

export async function openForALook({ repository, base, patch, report }: Asked): Promise<Opened> {
  const changed = await freshCopy({ repository, commit: base })
  await must('git', ['apply', '--whitespace=nowarn', '-'], { in: changed.folder, says: patch })
  await commitAll(changed.folder, 'The change')
  const place = await prepare({ repository: changed.folder, commit: 'HEAD', report, steps: 'second-look.md' })
  await writeFile(join(place.folder, 'given/change.patch'), patch)
  return { changed, place }
}
export async function whatWasFound({ changed, place }: Opened, by: Look['by'], allowed: Allowed, workers = 2): Promise<Look> {
  const { files } = await readChange({ repository: changed.folder, base: 'HEAD', change: place.folder }), tests = files.filter((file) => file.how !== 'removed' && file.plain && judgedByItsCases.test(file.path)).map((file) => file.path), known = await runTests(changed, { files: files.filter((file) => file.how === 'changed' && tests.includes(file.path)).map((file) => file.path), workers, allowed })
  for (const path of tests) { await mkdir(dirname(join(changed.folder, path)), { recursive: true }); await copyFile(join(place.folder, path), join(changed.folder, path)) }
  const shown = [...await runTests(changed, { files: tests, workers, allowed })].filter(([name, { state, says }]) => state === 'failed' && says.startsWith('AssertionError: ') && known.get(name)?.state !== 'failed'), cases = shown.map(([name, { says }]) => `${name}: ${says.split('\n')[0] ?? ''}`), text = await readIfThere(join(place.folder, 'given/look.json')), said = text === undefined ? undefined : saidIn(text)
  return { by, cases, why: said?.why ?? '', found: cases.length > 0 ? 'a fault that a case shows' : said === undefined ? 'no answer' : said.found === 'nothing' ? 'nothing' : 'a doubt' }
}
function saidIn(text: string): z.infer<typeof Said> | undefined {
  try { return Said.parse(JSON.parse(text)) } catch (error) { if (!(error instanceof SyntaxError) && !(error instanceof z.ZodError)) throw error; return undefined }
}
export async function lookAgain(asked: Asked, { command, minutes, pass, allowed, workers }: { readonly command: string; readonly minutes: number; readonly pass: readonly string[]; readonly allowed: Allowed; readonly workers: number }): Promise<Look> {
  const opened = await openForALook(asked)
  try { await letAgentWork(opened.place, { command, minutes, pass }); return await whatWasFound(opened, 'an agent', allowed, workers) } finally { await removeCopy(opened.place); await removeCopy(opened.changed) }
}
export const readPatch = (folder: string): Promise<string> => readFile(join(folder, 'change.patch'), 'utf8')
export const ofAPerson = (found: string | undefined, why: string | undefined): Look | undefined => { const said = Said.safeParse({ found, why }); return said.success ? { by: 'a person', found: said.data.found === 'nothing' ? 'nothing' : 'a doubt', why: said.data.why, cases: [] } : undefined }
