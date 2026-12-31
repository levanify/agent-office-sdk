import { Effect } from 'effect'
import { readFile } from 'node:fs/promises'
import {
  CannotStart,
  localFolder,
  recordOf,
  startLocalDatabase,
  toolsBesideUs,
  toolsInContainer,
  type PostgresTools,
  type RecordPlace,
} from '@office/server'
import { readSettings } from './settings.ts'

export interface Place extends RecordPlace {
  readonly owner: string
  readonly password: string
  readonly files: string
  readonly address: string
  readonly tools: PostgresTools
}
export const placeHere = Effect.fn('placeHere')(function* () {
  if (process.env['OFFICE_DATABASE'] === undefined) {
    const files = `${localFolder()}files`
    return {
      ...(yield* startLocalDatabase()),
      files,
      address: 'http://localhost:4100',
      tools: toolsInContainer(),
      ...recordOf({ files }),
    }
  }
  const {
    database: { owner, password },
    files,
    record,
    address,
  } = yield* readSettings(
    { ...process.env, OFFICE_LICENCE_FILE: undefined, OFFICE_TRIAL_FILE: undefined },
    (path) => readFile(path, 'utf8'),
    undefined,
  )
  if (typeof files !== 'string')
    return yield* new CannotStart({ message: 'This command works with files in a folder, and here they are in a bucket. Back up the database with its own tools, and copy the bucket' }
    )
  return { owner, password, files, address, tools: toolsBesideUs(owner), ...recordOf({ files, record }) }
})
