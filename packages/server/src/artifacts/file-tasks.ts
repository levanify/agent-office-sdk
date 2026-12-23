import type { MergeInputs, MergeFiles } from './merge-files.ts'
import type { PdfInputs, PdfFiles } from './pdf-files.ts'
import type {
  DelimitedInput,
  DelimitedOutput,
  ArtifactId,
  CameBack,
  PersonId,
  Recorded,
  Refusal,
  Role,
  SettleContext,
  SlideOutput,
  StoredEdit,
  Touch,
  Unsettled,
} from '@office/core'
import type { FontBook, Cut, Pages, SeenPart } from '@office/draw'
import type { Fault } from '@office/ooxml'
import type { PasswordWork } from './office-password.ts'
import type { BoundEditor } from './bound-editor.ts'
import type { CellWindow, CellPage } from './past-cell.ts'
import type { Placed } from './placed-marks.ts'
import type { Looked, Sought, Written as WrittenChange } from './who-wrote.ts'
import type {
  BoardSource,
  CitedFile,
  Copy,
  CopyOf,
  Difference,
  FileDifference,
  FilesCompared,
  PlacedLink,
  ReadAsk,
  ReadPart,
  SearchEntry,
  Written,
  WrittenFormat,
} from './served-type.ts'
export interface Paper {
  readonly name: string
  readonly title: string
  readonly type: string
  readonly from: number
  readonly revision: number
  readonly snapshot: Uint8Array
  readonly changes: readonly Uint8Array[]
  readonly lost?: readonly string[]
}
export interface PrintedEntry extends SearchEntry {
  readonly print: string
}
export interface Begun {
  readonly pdfBates?: readonly string[]
  readonly snapshot: Uint8Array
  readonly notes: readonly string[]
  readonly entries: readonly PrintedEntry[]
  readonly links: readonly PlacedLink[]
  readonly cites: readonly CitedFile[]
  readonly signed: boolean
}
export type Beginning =
  | BoardSource
  | { readonly kind: 'empty'; readonly title: string }
  | {
      readonly kind: 'office'
      readonly delimited?: DelimitedInput | undefined
      readonly bytes: Uint8Array
      readonly name: string
    }
  | {
      readonly kind: 'copy'
      readonly boardTemplate?: CopyOf['boardTemplate']
      readonly of: Paper
      readonly role: Role
      readonly from: ArtifactId
      readonly title: string
    }
  | {
      readonly kind: 'compared'
      readonly left: Paper
      readonly right: Paper
      readonly from: ArtifactId
      readonly title: string
      readonly author: { readonly id: string; readonly name: string }
    }
interface WithLinks {
  readonly links: readonly PlacedLink[]
}
export interface Picture extends WithLinks {
  readonly bytes: Uint8Array
  readonly notExact: readonly string[]
  readonly pages: number
  readonly marks: Readonly<Record<string, string>>
}
type Told<Part> = Part extends SeenPart ? Omit<Part, 'page' | 'media'> : never
export interface PartSeen extends WithLinks {
  readonly view: Told<SeenPart> & {
    readonly drawing: string
    readonly width: number
    readonly height: number
    readonly notExact?: readonly string[]
  }
  readonly marks: Readonly<Record<string, string>>
}
export interface PartRead extends WithLinks {
  readonly part: ReadPart
}
interface Task<Takes, Gives> {
  readonly takes: Takes
  readonly gives: Gives
}
export interface Tasks {
  readonly pdfFiles: Task<PdfInputs, PdfFiles>
  readonly mergeFiles: Task<MergeInputs, MergeFiles>
  readonly begin: Task<{ readonly type: string; readonly from: Beginning; readonly now: string }, Begun>
  readonly save: Task<{ readonly of: Paper }, Uint8Array>
  readonly send: Task<
    { readonly of: Paper; readonly role: Role; readonly editingAs?: PersonId | undefined },
    Uint8Array
  >
  readonly read: Task<{ readonly of: Paper; readonly ask: ReadAsk }, PartRead>
  readonly compareFiles: Task<
    {
      readonly left: Paper
      readonly right: Paper
      readonly categories: readonly FileDifference['category'][] | undefined
    },
    FilesCompared
  >
  readonly compare: Task<{ readonly before: Paper; readonly after: Paper }, readonly Difference[]>
  readonly links: Task<
    { readonly of: Paper; readonly shown?: { readonly role: Role; readonly place: string | undefined } },
    readonly PlacedLink[]
  >
  readonly cites: Task<{ readonly of: Paper; readonly role: Role }, readonly string[]>
  readonly cellHistory: Task<CellWindow, CellPage>
  readonly whoWrote: Task<
    {
      readonly of: Paper
      readonly left: readonly Sought[]
      readonly undone: readonly string[]
      readonly newestFirst: readonly WrittenChange[]
    },
    Looked
  >
  readonly entries: Task<{ readonly of: Paper }, readonly PrintedEntry[]>
  readonly marks: Task<{ readonly of: Paper; readonly places: readonly string[] }, Readonly<Record<string, Placed>>>
  readonly write: Task<
    {
      readonly of: Paper
      readonly how: {
        readonly copy: Copy
        readonly delimited?: DelimitedOutput | undefined
        readonly format: WrittenFormat
        readonly place: string | undefined
      }
    },
    Written & WithLinks & { readonly faults: readonly Fault[] }
  >
  readonly pdf: Task<
    {
      readonly now: string
      readonly made: Date
      readonly slides?: SlideOutput | undefined
      readonly of: Paper
      readonly place: string | undefined
      readonly role: Role
    },
    WithLinks & { readonly bytes: Uint8Array; readonly notExact: readonly string[] }
  >
  readonly picture: Task<
    {
      readonly now: string
      readonly slides?: SlideOutput | undefined
      readonly of: Paper
      readonly place: string | undefined
      readonly index: number
      readonly role: Role
      readonly image?: { readonly format: 'png' | 'jpeg'; readonly width: number | undefined } | undefined
    },
    Picture
  >
  readonly view: Task<{ readonly of: Paper; readonly place: string | undefined; readonly role: Role }, PartSeen>
  readonly calculate: Task<
    { readonly of: Paper; readonly unsettled: Unsettled; readonly settle: SettleContext },
    { readonly recorded: Recorded; readonly meant: readonly Touch[] }
  >
  readonly goBack: Task<
    {
      readonly editor: BoundEditor
      readonly of: Paper
      readonly edits: readonly StoredEdit[]
      readonly startsFrom: readonly unknown[]
      readonly settle: SettleContext
    },
    Recorded
  >
  readonly comeBack: Task<
    {
      readonly of: Paper
      readonly gave: Uint8Array
      readonly came: Uint8Array
      readonly name: string
      readonly now: string
      readonly who: { readonly person: string; readonly isOwner: boolean }
    },
    CameBack
  >
  readonly cut: Task<
    { readonly pictures: readonly { readonly picture: Uint8Array; readonly cut: Cut }[] },
    readonly (Uint8Array | undefined)[]
  >
  readonly password: Task<PasswordWork, Uint8Array>
  readonly signatures: Task<{ readonly bytes: Uint8Array }, readonly string[]>
  readonly countPages: Task<{ readonly bytes: Uint8Array; readonly name: string }, number | null>
}
export type TaskName = keyof Tasks
export type Asked<K extends TaskName = TaskName> = {
  readonly [P in K]: { readonly name: P; readonly takes: Tasks[P]['takes'] }
}[K]
export interface Workshop {
  readonly run: <K extends TaskName>(
    name: K,
    takes: Tasks[K]['takes'],
    whose: readonly string[],
  ) => Promise<Tasks[K]['gives'] | Refusal>
  readonly close: () => Promise<void>
}
export interface Painter {
  readonly fonts?: FontBook
  readonly still?: (
    pages: Pages,
    index: number,
    image: { readonly format: 'png' | 'jpeg'; readonly width: number | undefined },
  ) => Promise<{ readonly bytes: Uint8Array; readonly notExact: readonly string[] } | Refusal>
  readonly cut?: (bytes: Uint8Array, cut: Cut) => Promise<Uint8Array | undefined>
  readonly picture: (
    pages: Pages,
    index: number,
  ) => Promise<{ readonly bytes: Uint8Array; readonly notExact: readonly string[] } | Refusal>
  readonly pdf: (
    pages: Pages,
    title: string,
    made?: Date,
  ) => Promise<{ readonly bytes: Uint8Array; readonly notExact: readonly string[] } | Refusal>
  readonly forChat: (
    pages: Pages,
  ) => Promise<{ readonly drawing: string; readonly notExact: readonly string[] } | Refusal>
}
