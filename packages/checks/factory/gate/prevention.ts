import { access, mkdir, rm, writeFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import type { Place } from '../closed/fresh-copy.ts'
import type { Entry, Owes } from '../mistakes/entry.ts'
import { lintProblems, typeProblems } from './code-problems.ts'
import { askPerson, note, refuse, type Finding } from './findings.ts'

async function refuses(place: Place, { file, code }: { readonly file: string; readonly code: string }): Promise<readonly string[]> {
  const at = join(place.folder, file)
  await mkdir(dirname(at), { recursive: true })
  await writeFile(at, code)
  try { return [...await typeProblems(place), ...await lintProblems(place, [file])].filter((problem) => problem.file === file).map((problem) => problem.says) } finally { await rm(at) }
}
const isThere = (path: string): Promise<boolean> => access(path).then(() => true, () => false)

interface Wanted { readonly entry: Entry; readonly owes: Owes; readonly base: Place; readonly changed: Place; readonly withRule: boolean }
export async function judgePrevention({ entry, owes, base, changed, withRule }: Wanted): Promise<readonly Finding[]> {
  const { prevention } = entry
  if (prevention === null) return owes === 'nothing more' ? [] : [refuse(`This is ${entry.serious === null ? 'the second mistake' : 'a serious mistake, or not the first'} of the kind "${entry.kind}". It is accepted only together with a layout, a type or a lint rule that refuses the old mistake. Say which in "prevention"`)]
  if ('notPossible' in prevention) return [askPerson(`The agent says that nothing can prevent this kind: ${prevention.notPossible}`)]
  if (prevention.by === 'lint' && !withRule) return [refuse('A lint rule comes as a change of its own. Hand it in beside this one with --rule')]
  const { oldMistake } = prevention
  if (await isThere(join(changed.folder, oldMistake.file)) || await isThere(join(base.folder, oldMistake.file))) return [refuse(`${oldMistake.file} exists. Try the old mistake in a file with a new name`)]
  const before = await refuses(base, oldMistake), after = await refuses(changed, oldMistake)
  if (before.length > 0) return [refuse(`The old mistake was refused before this change too, so it is not the mistake that happened: ${before[0] ?? ''}`)]
  return after.length > 0 ? [note(`The old mistake was tried again, and is refused now: ${after[0] ?? ''}`)] : [refuse('The old mistake was tried again, and nothing refuses it')]
}
