import { Effect } from 'effect'
import { resolve } from 'node:path'
import { CannotBackUp, CannotStart, makeBackup } from '@office/server'
import { placeHere } from './place-here.ts'
import { report, tell } from './run.ts'

const backUp = Effect.fn('backUp')(function* ([folder]: readonly string[]) {
  if (folder === undefined) return yield* new CannotStart({ message: 'Name a new folder for the backup' })
  const { owner, files, tools } = yield* placeHere(),
    done = yield* makeBackup({ owner, files, to: resolve(folder), tools })
  tell(
    `The backup of ${done.at} is in ${folder}: the database and ${done.files.length} stored files. It holds everything, also passwords in locked form. Copy it to another computer, and keep it safe.`,
  )
})
yield *
  backUp(process.argv.slice(2)).catch((error: unknown) => {
    if (error instanceof CannotBackUp || error instanceof CannotStart) process.stderr.write(`${error.message}\n`)
    else report(error)
    process.exitCode = 1
  })
