import { resolve } from 'node:path'
import { CannotBackUp, localFolder, makeBackup, startLocalDatabase } from '../../server/src/public.ts'

// node packages/checks/run/backup.mjs [folder]
// Writes the database and the stored files of this computer into a new folder, as they are at one moment. The server may go on.
const to = resolve(process.argv[2] ?? `${localFolder()}backups/${new Date().toISOString().replace(/\D/g, '').slice(0, 14)}`)
try {
  const { owner } = await startLocalDatabase(), { files, missing, at } = await makeBackup({ owner, files: `${localFolder()}files`, to })
  process.stdout.write(`The backup of ${at} is in ${to}: the database and ${files.length} files. It holds everything, also passwords in locked form, so keep it safe.\n`)
  if (missing.length > 0) { process.stdout.write(`${missing.length} files that the database mentions are not on the disk. They are listed under "missing" in backup.json.\n`); process.exitCode = 1 }
} catch (error) {
  if (!(error instanceof CannotBackUp)) throw error
  process.stdout.write(`${error.message}\n`)
  process.exitCode = 1
}
