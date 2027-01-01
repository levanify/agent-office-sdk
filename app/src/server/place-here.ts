import { Effect } from 'effect'
import {
  type DiskRefused,
  CannotStart,
  localFolder,
  recordOf,
  startLocalDatabase,
  toolsBesideUs,
  toolsInContainer,
  type PostgresTools,
  type RecordPlace,
} from '@office/server/effect'
import { environment } from './environment.ts'
import { readSettings, textOf } from './settings.ts'

export interface Place extends RecordPlace {
  readonly owner: string
  readonly password: string
  readonly files: string
  readonly address: string
  readonly tools: PostgresTools
}
export const placeHere: Effect.Effect<Place, CannotStart | DiskRefused> = Effect.gen(function* () {
  const here = yield* environment
  if (here['OFFICE_DATABASE'] === undefined) {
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
  } = yield* readSettings({ ...here, OFFICE_LICENCE_FILE: undefined, OFFICE_TRIAL_FILE: undefined }, textOf, undefined)
  if (typeof files !== 'string')
    return yield* new CannotStart({
      message:
        'This command works with files in a folder, and here they are in a bucket. Back up the database with its own tools, and copy the bucket',
    })
  return { owner, password, files, address, tools: toolsBesideUs(owner), ...recordOf({ files, record }) }
})
