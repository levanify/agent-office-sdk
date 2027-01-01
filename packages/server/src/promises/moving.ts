import * as backups from '../deploy/backup.ts'
import * as arriving from '../deploy/move-in.ts'
import * as leaving from '../deploy/move-out.ts'
import * as restoring from '../deploy/restore.ts'
import { promised } from '../store/db/running.ts'
import { placeFrom, type OutsidePlace } from './storage.ts'

export interface RestoreOptions extends Omit<restoring.RestoreOptions, 'outside'> {
  readonly outside: OutsidePlace
}
type Finish = Omit<Parameters<typeof leaving.finishMove>[0], 'outside'> & { readonly outside: OutsidePlace }
type Open = Omit<Parameters<typeof arriving.openMovedIn>[0], 'outside'> & { readonly outside: OutsidePlace }

export const makeBackup = promised(backups.makeBackup)
export const restoreBackup = promised((options: RestoreOptions) =>
  restoring.restoreBackup({ ...options, outside: placeFrom(options.outside) }),
)
export const forgetBefore = promised(restoring.forgetBefore)
export const moveOut = promised(leaving.moveOut)
export const stayHere = promised(leaving.stayHere)
export const finishMove = promised((options: Finish) =>
  leaving.finishMove({ ...options, outside: placeFrom(options.outside) }),
)
export const moveIn = promised(arriving.moveIn)
export const forgetMovedIn = promised(arriving.forgetMovedIn)
export const openMovedIn = promised((options: Open) =>
  arriving.openMovedIn({ ...options, outside: placeFrom(options.outside) }),
)
