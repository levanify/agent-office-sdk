import type { FileKind, PersonHere } from '@office/core'
import type { HasMargin } from '@office/draw'
import type { Kept } from '@office/draw/editor'
import type { ReactNode } from 'react'
import type { Recovery } from './edit-journal.ts'
import type { Problem } from './failure.ts'
import type { Extension } from './library.ts'
import type { Work } from './page-runner.ts'
import type { Snapshot, Wire } from './wire.ts'
import type { WorkHost } from './work-host.ts'

export interface OpenParts<E extends Extension = Extension> {
  readonly wire: Wire
  readonly id: string
  readonly kind: FileKind | E
  readonly recovery?: Recovery | undefined
  readonly snapshot: Snapshot
  readonly me: PersonHere
  readonly serverDoes: ReadonlySet<string> | undefined
  readonly toReview: (address: string) => void
  readonly toApprove: (address: string | undefined, left: () => void) => void
  readonly openFile: (id: string, place?: string) => void
  readonly othersChanged: () => void
  readonly placed: (place: string) => void
  readonly titled: (title: string) => void
  readonly mayLess: (kept: readonly Kept[]) => void
  readonly endedFor: () => void
  readonly onlyReads: () => boolean
  readonly stopped: () => void
  readonly kept: readonly Kept[]
}
export interface Opened<E extends Extension = Extension> {
  readonly host: WorkHost<HasMargin, FileKind | E>
  readonly editor: () => ReactNode
}
export type OpenerOf<E extends Extension = never> = (parts: OpenParts<E>) => Work<Opened<E>>
export type Openers<E extends Extension = never> = Readonly<Record<FileKind | E, Work<OpenerOf<E>>>>
export type FileState<E extends Extension = Extension> =
  | { readonly state: 'opening' }
  | { readonly state: 'open'; readonly opened: Opened<E> }
  | { readonly state: 'failed'; readonly failure: Problem }
