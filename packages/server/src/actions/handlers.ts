import type { ActionName } from '@office/core'
import { Result, Schema } from 'effect'
import { readAs } from '@office/core'
import { create } from './create.ts'
import { decideWith } from './decide.ts'
import { delete_ } from './delete.ts'
import { download } from './download.ts'
import { edit } from './edit.ts'
import { fetch } from './fetch.ts'
import type { Handlers } from './handler.ts'
import { merge } from './merge.ts'
import { open } from './open.ts'
import { restore } from './restore.ts'
import { search } from './search.ts'
import type { SharedSelections } from '../live/shared-selections.ts'
import { session } from './session.ts'
import { share } from './share.ts'
import { undo } from './undo.ts'
import { upload } from './upload.ts'

const ActionNames: Readonly<Schema.Codec<ActionName, unknown>> = Schema.Literals([
  'search',
  'fetch',
  'download',
  'open',
  'upload',
  'create',
  'edit',
  'undo',
  'restore',
  'merge',
  'share',
  'delete',
  'decide',
  'session',
])
export function allHandlers(selections: SharedSelections): Handlers {
  const { control, presenting } = session(selections)
  const asked = {
    search: search(),
    fetch: fetch(presenting),
    download: download(),
    open: open(),
    upload: upload(),
    create: create(),
    edit: edit(),
    undo: undo(),
    restore: restore(),
    merge: merge(),
    share: share(),
    delete: delete_(),
  } as const
  return Object.freeze({
    ...asked,
    session: control,
    decide: decideWith((action) => Object.entries(asked).find(([name]) => name === action)?.[1]),
  })
}
export const actionCalled = (name: string): ActionName | undefined => Result.getOrUndefined(readAs(ActionNames, name))
