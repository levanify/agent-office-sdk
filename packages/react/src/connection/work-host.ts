import type { Effect } from 'effect'
import type {
  ArtifactKind,
  ArtifactType,
  Attempt,
  FileHost,
  FileKind,
  FileView,
  Lost,
  PersonHere,
  RawEdit,
  Role,
} from '@office/core'
import type { Kept } from '@office/draw/editor'
import type { Comment, Source } from '@office/draw'
import type { EditorKind } from './library.ts'
import type { Finished } from './standing.ts'
import type { Recovery } from './edit-journal.ts'
import type { Work } from './page-runner.ts'
import type { Snapshot, Wire } from './wire.ts'
export interface CitedPage {
  readonly id: string
  readonly page: number | undefined
}
export type Ended = 'checking' | 'no_access' | 'deleted' | 'unreadable'
export interface WorkView<Reader, K extends ArtifactKind = EditorKind> extends FileView<Reader> {
  readonly kind: K
  readonly ended: Ended | undefined
  readonly isTooLarge?: boolean
  readonly hasRole: Role
  readonly signed: boolean
  readonly uploaded: boolean
  readonly toAsk: readonly Lost[]
  readonly kept: readonly Kept[]
  readonly source: CitedPage | undefined
  readonly comments: readonly Comment[]
  readonly sources: readonly Source[]
  readonly revertRefresh?: (at: string) => (() => Promise<void>) | undefined
  readonly addressOf: (anchor: string) => string | undefined
}
export interface WorkHost<Reader, K extends ArtifactKind = EditorKind> extends FileHost<Reader> {
  readonly view: () => WorkView<Reader, K>
  readonly goTo: (place: string) => void
  readonly showSource: (source: CitedPage | undefined) => void
  readonly typeAgain: (lost: Lost) => Attempt | undefined
  readonly finish: Effect.Effect<Finished>
  readonly forgetKept: () => void
  readonly endSignature: Work
  readonly refresh: () => void
  readonly close: () => void
}
export interface FileParts<Reader, Writer extends Reader, K extends ArtifactKind = FileKind> {
  readonly type: ArtifactType<string, Reader, Writer>
  readonly wire: Wire
  readonly id: string
  readonly kind: K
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
export interface Activity {
  readonly changed: () => void
  readonly tell: (message: string) => void
  readonly greeted: () => void
  readonly make: (edits: readonly RawEdit[], says: string, since: number) => string | Attempt
}
