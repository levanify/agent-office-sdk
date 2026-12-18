import { resolve } from 'node:path'
import { CannotBackUp, CannotRestore, localFolder, restoreBackup, startLocalDatabase } from '../../server/src/public.ts'

// node packages/checks/run/restore.mjs <folder of a backup> [--keep-access-of-backup]
// Puts a backup in the place of the database and the stored files of this computer. Stop the server first. What was there before is kept beside it.
const asked = process.argv.slice(2), folder = asked.find((a) => !a.startsWith('--')), say = (text) => { process.stdout.write(`${text}\n`) }
try {
  if (folder === undefined) throw new CannotRestore('no_folder', 'Name the folder of the backup')
  const { owner, password } = await startLocalDatabase()
  const done = await restoreBackup({ owner, password, files: `${localFolder()}files`, generationFile: `${localFolder()}generation`, from: resolve(folder), keepAccessOfBackup: asked.includes('--keep-access-of-backup') })
  say(`We went back to ${done.backupOf}, with ${done.files} files. This is generation ${done.generation}. Everybody has to sign in again, and agents have to be connected again (${done.sessionsEnded} sessions ended).`)
  say(done.accessSince === 'taken away again' ? `Access that was taken away since the backup was taken away again (${done.takenAgain} changes).` : 'Nobody checked who has left or lost access since the backup. Look through the people and what is shared before you let others in.')
  if (done.missing.length > 0) say(`${done.missing.length} files were missing already when the backup was made. They cannot be opened.`)
  if (done.withoutAdministrator.length > 0) say(`These organisations have no administrator now: ${done.withoutAdministrator.join(', ')}. Restore again with --keep-access-of-backup to get the administrators of that time.`)
  if (done.before !== undefined) say(`What was there before is kept as the database ${done.before.database} and the folder ${done.before.files}. Delete both when you are sure.`)
} catch (error) {
  if (!(error instanceof CannotRestore) && !(error instanceof CannotBackUp)) throw error
  say(error.message)
  process.exitCode = 1
}
