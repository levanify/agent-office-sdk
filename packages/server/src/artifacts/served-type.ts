import type { Navigation, Viewport } from '@office/pdf'
import type {
  DelimitedInput,
  DelimitedOutput,
  BoardPlacement,
  CellFind,
  RecordOrder,
  RecordGrid,
  RecordSchedule,
  RecordBoard,
  RecordDashboard,
  RecordFilter,
  RecordGroup,
  FilterView,
  DuplicateKeys,
  SplitFields,
  SlideOutput,
} from '@office/core'
import type {
  Address,
  ArtifactId,
  ArtifactType,
  CameBack,
  CellReply,
  PdfReply,
  PdfLayerReply,
  FrameReply,
  EdgeReply,
  TableFieldReply,
  RecordReply,
  ChangesAsked,
  Context,
  ArtifactKind,
  LinkedRange,
  PersonId,
  Place,
  RawEdit,
  Recorded,
  Refusal,
  Returning,
  Role,
  StoredEdit,
  WhatChanged,
} from '@office/core'
import type { FontBook, Pages, PictureCutter, SeenPart, SourceKind, TraceStep } from '@office/draw'

export type ReadKind = 'outline' | 'content' | 'object' | 'comments' | 'trace'
export interface ReadAsk {
  readonly editingAs?: PersonId | undefined
  readonly revision?: number
  readonly what: ReadKind
  readonly place: string | undefined
  readonly after: string | undefined
  readonly limit: number
  readonly role: Role
  readonly recordGroup?: RecordGroup | undefined
  readonly recordFilter?: RecordFilter | undefined
  readonly recordGrid?: RecordGrid | undefined
  readonly recordOrder?: RecordOrder | undefined
  readonly filterView?: FilterView | undefined
  readonly duplicates?: DuplicateKeys | undefined
  readonly split?: SplitFields | undefined
  readonly find?: CellFind | undefined
  readonly only?: SourceKind | undefined
}
export interface Comment {
  readonly id: string
  readonly place: string
  readonly by: string
  readonly text: string
  readonly open: boolean
  readonly at?: string
  readonly replyTo?: string
}
export interface ReadPart {
  readonly recordSchedule?: RecordSchedule
  readonly recordBoard?: RecordBoard
  readonly recordDashboard?: RecordDashboard
  readonly notes?: readonly string[]
  readonly objects?: readonly {
    readonly place: string
    readonly id: string
    readonly kind: string
    readonly text?: string
    readonly pdf?: PdfReply
    readonly pdfLayer?: PdfLayerReply
    readonly frame?: FrameReply
    readonly edge?: EdgeReply
    readonly fields?: readonly TableFieldReply[]
    readonly record?: RecordReply
    readonly cell?: CellReply
    readonly numberFormat?: string
  }[]
  readonly outline?: readonly {
    readonly place: string
    readonly title: string
    readonly id?: string
    readonly parent?: string
  }[]
  readonly cells?: readonly (readonly CellReply[])[]
  readonly range?: string
  readonly text?: readonly {
    readonly place: string
    readonly text: string
    readonly id?: string
    readonly kind?: string
  }[]
  readonly comments?: readonly Comment[]
  readonly sources?: readonly TraceStep[]
  readonly complete?: boolean
  readonly stopped?: 'work_limit' | 'page_limit'
  readonly marks: ReadonlyMap<Place, string>
  readonly next?: string
}
export interface SearchEntry {
  readonly place: string
  readonly shownAt: string
  readonly title: string
  readonly text: string
  readonly role: Role
}
export interface PlacedLink {
  readonly id: string
  readonly shownAt: string
  readonly artifact: ArtifactId
  readonly address: Address
  readonly sourcePlace: Place
  readonly revision: number
  readonly mark: string
  readonly shown: string
}
export interface CitedFile {
  readonly file: string
  readonly page: number | undefined
  readonly shownAt: string | undefined
}
export type Copy = 'full' | 'clean' | 'numbers' | 'refresh'
export interface NotCurrent {
  readonly place: string
  readonly state: 'may_be_old' | 'out_of_date' | 'missing'
  readonly lastKnown?: string | number | boolean | null
  readonly confirmable?: true
  readonly formulaRemoved?: true
  readonly noted?: boolean
}
export interface OfficeSelection {
  readonly title: string
  readonly place: string
  readonly copy: Copy
  readonly renderer?: {
    readonly fonts: FontBook
    readonly picture: (
      pages: Pages,
      index: number,
    ) => Promise<{ readonly bytes: Uint8Array; readonly notExact: readonly string[] } | Refusal>
  }
}
export interface BoardSource {
  readonly kind: 'boardPages'
  readonly title: string
  readonly from: string
  readonly pages: readonly BoardPlacement[]
  readonly files: readonly { readonly id: string; readonly name: string; readonly bytes: Uint8Array }[]
}
export type ImportPages = (
  source: BoardSource,
  renderer: NonNullable<OfficeSelection['renderer']>,
) => Promise<{ readonly snapshot: Uint8Array; readonly notes: readonly string[] } | Refusal>
export type DocumentCopy = 'doc' | 'odt' | 'rtf' | 'html'
export type WrittenFormat = 'office' | 'csv' | 'tsv' | 'ods' | 'xls' | 'xlsb' | DocumentCopy
export interface Written {
  readonly notes?: readonly string[]
  readonly onceEdited?: readonly string[]
  readonly notExact?: readonly string[]
  readonly bytes: Uint8Array
  readonly type: string
  readonly ending: string
  readonly notCurrent: readonly NotCurrent[]
}
export interface Difference {
  readonly category?: string
  readonly detail?: string
  readonly location?: string
  readonly place: string
  readonly before?: CellReply
  readonly after?: CellReply
  readonly textBefore?: string
  readonly textAfter?: string
}
export interface FileDifference extends Omit<Difference, 'category'> {
  readonly category: 'words' | 'formatting' | 'layout'
  readonly change: 'inserted' | 'removed' | 'moved' | 'changed'
  readonly left?: string
  readonly right?: string
  readonly uncertain?: true
}
export interface FilesCompared {
  readonly differences: readonly FileDifference[]
  readonly notCompared: readonly string[]
}
export interface Comparing {
  readonly between: (
    left: Uint8Array,
    right: Uint8Array,
    categories: readonly FileDifference['category'][] | undefined,
  ) => FilesCompared
  readonly tracked: (
    left: Uint8Array,
    right: Uint8Array,
    context: Pick<Context, 'ids' | 'author' | 'authorName' | 'now'>,
  ) => { readonly snapshot: Uint8Array; readonly notes: readonly string[] }
}
export interface GuardedPart {
  readonly place: string
  readonly what: string
  readonly role: 'commenter' | 'editor'
  readonly from: ArtifactId | undefined
}
export interface CopyOf {
  readonly boardTemplate?: { readonly tags: readonly string[] } | undefined
  readonly role: Role
  readonly from: ArtifactId
  readonly cut?: PictureCutter
  readonly title?: string
}
export interface Happened {
  readonly id: string
  readonly revision: number
  readonly undoes: readonly string[]
  readonly ways: string
}
export interface Followed {
  readonly at: Place | undefined
  readonly hasMoved: boolean
}
export type TrailOf = (happened: readonly Happened[], way?: 'on' | 'back') => (place: Place, since: number) => Followed
export type SourceValue = Omit<LinkedRange, 'artifact' | 'address' | 'revision'>

type OptionalProvider<T> = T | { readonly [Key in keyof T]?: never }
export type ServedType<Reader, Writer extends Reader> = ArtifactProvider<Reader, Writer> &
  OptionalProvider<OfficeProvider<Reader>> &
  OptionalProvider<LinkProvider<Reader>>

export interface FormulaListing {
  readonly name: string
  readonly syntax: string
}
interface ArtifactProvider<Reader, Writer extends Reader> {
  readonly writeXls?: (reader: Reader, copy: Copy, place?: string) => Written | Refusal
  readonly delimited?: {
    readonly read: (
      bytes: Uint8Array,
      name: string,
      settings: DelimitedInput,
    ) => ReturnType<OfficeProvider<Reader>['readOffice']>
    readonly write: (
      reader: Reader,
      format: 'csv' | 'tsv',
      place: string | undefined,
      settings: DelimitedOutput,
    ) => Written | Refusal
  }
  readonly writeXlsb?: (reader: Reader, copy: Copy, place?: string) => Written | Refusal
  readonly writeOds?: (reader: Reader, copy: Copy) => Written | Refusal
  readonly convert?: (
    reader: Reader,
    format: DocumentCopy,
    how: { readonly copy: Copy; readonly cut?: PictureCutter; readonly title?: string },
  ) => Written | Refusal
  readonly importPages?: ImportPages
  readonly comparing?: Comparing
  readonly exportSelection?: (reader: Reader, selection: OfficeSelection) => Promise<Written | Refusal>
  readonly formulas?: readonly FormulaListing[]
  readonly name: ArtifactKind
  readonly core: ArtifactType<string, Reader, Writer>
  readonly common: readonly string[]
  readonly read: (reader: Reader, ask: ReadAsk) => ReadPart | Refusal
  readonly searchEntries: (reader: Reader) => readonly SearchEntry[]
  readonly pages?: (
    reader: Reader,
    place: string | undefined,
    title: string,
    slides?: SlideOutput,
    now?: string,
  ) => Pages | Refusal
  readonly seen?: (reader: Reader, place: string | undefined) => SeenPart | Refusal
  readonly placeOf: (reader: Reader, address: string) => Place | undefined
  readonly shownAt: (reader: Reader, place: Place) => string | undefined
  readonly valueAt?: (reader: Reader, address: string) => SourceValue | undefined
  readonly marks: (reader: Reader) => (place: Place) => string | undefined
  readonly cites?: (reader: Reader) => readonly CitedFile[]
  readonly leftAsItWas?: (reader: Reader, edits: readonly RawEdit[]) => readonly string[]
  readonly changed: (reader: Reader, recorded: Recorded, asked: ChangesAsked) => WhatChanged
  readonly differences: (before: Reader, after: Reader) => readonly Difference[]
  readonly guarded: (reader: Reader) => readonly GuardedPart[]
  readonly copy: (reader: Reader, of: CopyOf) => Uint8Array | Refusal
  readonly pdfBates?: (reader: Reader) => readonly string[]
  readonly pdfViewport?: (reader: Reader, request: Navigation) => Viewport | Refusal
  readonly clientSnapshot?: (reader: Reader, role: Role) => Uint8Array
  readonly weighs?: (snapshot: Uint8Array) => number
  readonly snapshotFor: (
    reader: Reader,
    role: Role,
    cut?: PictureCutter,
    title?: string,
    editingAs?: PersonId,
  ) => Uint8Array
  readonly cameBack?: (how: Returning) => CameBack | Refusal
  readonly contentIn?: (reader: Reader, place: Place) => ReadonlyMap<Place, string>
  readonly cellsWritten?: (reader: Reader, edit: StoredEdit) => readonly Place[]
  readonly halvesOf?: (reader: Reader, edit: StoredEdit) => readonly StoredEdit[] | undefined
  readonly whatIsLeft?: (reader: Reader, edit: StoredEdit) => StoredEdit | undefined
  readonly overWhatIsThere?: (reader: Reader, edit: StoredEdit) => StoredEdit | undefined
  readonly withoutNumbers: (reader: Reader, lost: ReadonlySet<string>, context: Context) => readonly StoredEdit[]
  readonly wentIn?: (recorded: Recorded) => string | undefined
  readonly trail?: TrailOf
  readonly signedBy?: (edits: readonly StoredEdit[]) => readonly string[]
  readonly changeFor: (recorded: Recorded, role: Role, reader: Reader) => Recorded | 'open it again'
}

interface OfficeProvider<Reader> {
  readonly endings: readonly string[]
  readonly readOffice: (
    bytes: Uint8Array,
    name: string,
  ) => { readonly snapshot: Uint8Array; readonly notes: readonly string[] } | Refusal
  readonly writeOffice: (
    reader: Reader,
    how: {
      readonly copy: Copy
      readonly format: 'office' | 'csv' | 'tsv'
      readonly place: string | undefined
      readonly cut?: PictureCutter
      readonly title: string
    },
  ) => Written | Refusal
}

interface LinkProvider<Reader> {
  readonly links: (reader: Reader) => readonly PlacedLink[]
  readonly linksShown: (reader: Reader, place: string | undefined) => readonly PlacedLink[]
}
