import { resolve } from 'node:path'
import { CannotBackUp, CannotRestore, CannotStart, forgetBefore, restoreBackup, type Restored } from '@office/server'
import { placeHere } from './place-here.ts'
import { report, tell } from './run.ts'

const openAnyway = '--open-without-knowing', asItWas = '--as-it-was', forget = '--forget-before'
const how = `Name the folder of the backup. After it you may write:
  ${openAnyway}   goes on although the record of what was taken away is missing or not whole
  ${asItWas}            gives everybody the access that they had then, also who has left since, and brings back files that were deleted for good
Without a folder:
  ${forget}        deletes what earlier restores have kept beside`
const whatCameOfAccess = ({ accessSince, takenAgain, filesDeletedAgain, notKnown }: Restored): readonly string[] => {
  if (accessSince === 'not looked at') return ['You asked for everything as it was. Whoever has left or lost access since the backup can get in again. Look through the people and what is shared before you let others in.']
  return [
    ...notKnown.map((sentence) => `${sentence}.`),
    ...(notKnown.length === 0 ? ['Everything that was taken away since the backup is known.'] : ['Look through the people and what is shared before you let others in.']),
    `Access was taken away again (${takenAgain} changes), and files were deleted for good again (${filesDeletedAgain}). If somebody got access back since the backup, give it to them once more.`,
  ]
}
async function restore(asked: readonly string[]): Promise<void> {
  const [folder] = asked.filter((a) => !a.startsWith('--')), options = asked.filter((a) => a.startsWith('--')), wrong = options.find((a) => ![openAnyway, asItWas, forget].includes(a))
  if (wrong !== undefined || (folder === undefined) !== options.includes(forget)) throw new CannotRestore('no_folder', how)
  const { owner, password, files, outside, generationFile, tools } = await placeHere()
  if (folder === undefined) { const { databases, folders } = await forgetBefore(owner, files); tell(`Deleted ${databases.length} databases and ${folders.length} folders of earlier restores.`); return }
  const done = await restoreBackup({ owner, password, files, outside, generationFile, tools, from: resolve(folder), keepAccessOfBackup: options.includes(asItWas), openWithoutKnowing: options.includes(openAnyway) })
  tell(`We went back to ${done.backupOf}, with ${done.files} stored files. This is generation ${done.generation}. Everybody has to sign in again, and agents have to be connected again (${done.sessionsEnded} sessions ended). Nothing that waited for an approval can be approved any more.`)
  for (const line of whatCameOfAccess(done)) tell(line)
  if (done.withoutAdministrator.length > 0) tell(`These organisations have no administrator now: ${done.withoutAdministrator.join(', ')}. Restore again with ${asItWas} to get the administrators of that time.`)
  if (done.before !== undefined) tell(`What was here before is kept as the database ${done.before.database} and the folder ${done.before.files}. When you are sure, delete both with ${forget}.`)
}
await restore(process.argv.slice(2)).catch((error: unknown) => {
  if (error instanceof CannotRestore || error instanceof CannotBackUp || error instanceof CannotStart) process.stderr.write(`${error.message}${error instanceof CannotRestore && error.reason === 'not_known' ? `. If you want that, write ${openAnyway} behind the command` : ''}\n`)
  else report(error)
  process.exitCode = 1
})
