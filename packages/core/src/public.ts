export {
  isPreview,
  previewKinds,
  previewMeaning,
  previewOf,
  previewsIn,
  type PreviewKind,
  type PreviewWords,
} from './define/preview.ts'
export { subjectLevels, sortLanguage } from './define/subject-index.ts'
export { publication, type Publication, type PublicationEntry } from './define/publication.ts'
export type { RecordSchedule, ScheduleWindow } from './define/record-schedule.ts'
export { cardEdits, type CardEdits, type RecordBoard, type CardMove } from './define/record-kanban.ts'
export {
  dashboardLayout,
  type DashboardLayout,
  type RecordDashboard,
  type RecordBar,
} from './define/record-dashboard.ts'
export type { RecordHighlight } from './define/record-highlight.ts'
export { recordDetail, type RecordDetail } from './define/record-detail.ts'
export {
  recordFilter,
  type RecordFilter,
  recordRules,
  type RecordRules,
  recordGrid,
  recordOrder,
  type RecordOrder,
  type RecordGrid,
} from './define/record-grid.ts'
export { recordGroup, type RecordGroup, type DurationUnit, type Subtotal } from './define/record-group.ts'
export { delimitedInput, delimitedOutput, type DelimitedInput, type DelimitedOutput } from './define/delimited.ts'
export type { SlideOutput } from './actions/download.ts'
import { create } from './actions/create.ts'
import { decide } from './actions/decide.ts'
import { delete_ } from './actions/delete.ts'
import { download } from './actions/download.ts'
import { edit } from './actions/edit.ts'
import { fetch } from './actions/fetch.ts'
import { merge } from './actions/merge.ts'
import { open } from './actions/open.ts'
import { restore } from './actions/restore.ts'
import { search } from './actions/search.ts'
export { deckSession, mostPeopleListed, pdfSession, sessionFor } from './actions/session.ts'
import { session } from './actions/session.ts'
import { share } from './actions/share.ts'
import { undo } from './actions/undo.ts'
import { upload } from './actions/upload.ts'

export { workbookRegistration } from './define/registered-function.ts'
export { presentationControl, audienceMark, type AudienceMark } from './define/presentation.ts'
export { documentCanvas, drawingText, type DocumentCanvas } from './define/document-drawing.ts'
export * from './define/ids.ts'
export * from './define/place.ts'
export { partsOf, type TextPart } from './define/long-text.ts'
export * from './define/what-changed.ts'
export * from './define/refusal.ts'
export {
  defineEdit,
  defineEditLike,
  defineInverse,
  editThrough,
  inverseThrough,
  undoWith,
  type AnyStep,
  type Context,
  type Edit,
  type EditDefinition,
  type EditRole,
  type InputOf,
  type Inverse,
  type LinkedRange,
  type LinkedValue,
  type ListedEdit,
  type ListedInverse,
  type Cut,
  type OtherFile,
  type PictureCutter,
  type Prepared,
  type RawEdit,
  type Through,
  type Undo,
} from './define/edit.ts'
export * from './define/type.ts'
export { olderShape, type OlderShape } from './define/older-shape.ts'
export * from './define/states.ts'
export * from './define/role.ts'
export * from './define/action.ts'
export * from './changes/change.ts'
export * from './changes/open-artifact.ts'
export * from './changes/cancelled.ts'
export { OldNumbers } from './changes/old-numbers.ts'
export * from './changes/local-copy.ts'
export * from './merge/came-back.ts'
export { keptIn, type Kept } from './merge/kept-words.ts'
export { wordChanges, wordingOfBoth, type WordChange, type Wording } from './merge/wording.ts'
export { pairLines, likeness, longestRun, type LineToMatch, type Pairing, type Twins } from './merge/matching.ts'
export * from './messages/contract-version.ts'
export * from './messages/drafting.ts'
export * from './messages/file-host.ts'
export * from './messages/live.ts'
export * from './maths/round.ts'
export { power } from './maths/power.ts'
export { exponent, logarithm, logarithm10 } from './maths/exponent.ts'
export { boardPageEdits, type BoardPlacement } from './define/board-pages.ts'
export { roomScreen } from './define/board-room.ts'
export { filterScreen } from './define/filter-session.ts'
export { privateNotes, boardScreen } from './define/board-session.ts'
export type { BoardAt, BoardMove, BoardUpdate } from './define/board-at.ts'
export type { EdgeReply } from './define/board-media.ts'
export {
  type CellFind,
  FilterAsk,
  filterView,
  type FilterView,
  duplicateKeys,
  type DuplicateKeys,
  splitFields,
  type SplitFields,
} from './define/sheet-requests.ts'
export {
  fileKinds,
  artifactKinds,
  type ArtifactKind,
  fileFormats,
  fileKindForName,
  type FileKind,
  kinds,
} from './define/file-formats.ts'
export {
  cell,
  type CellReply,
  type PdfReply,
  type PdfLayerReply,
  type FrameReply,
  type TableFieldReply,
  type RecordReply,
  stateWords,
} from './define/fields.ts'

export const actions = Object.freeze({
  search,
  fetch,
  download,
  open,
  upload,
  create,
  edit,
  undo,
  restore,
  merge,
  share,
  delete: delete_,
  decide,
  session,
})
export type ActionName = keyof typeof actions
export { decide as decideAction } from './actions/decide.ts'
export { delete_ as deleteAction } from './actions/delete.ts'
export { edit as editAction } from './actions/edit.ts'
export { merge as mergeAction } from './actions/merge.ts'
export { open as openAction } from './actions/open.ts'
export { restore as restoreAction } from './actions/restore.ts'
export { search as searchAction } from './actions/search.ts'
export { session as sessionAction } from './actions/session.ts'
export { share as shareAction } from './actions/share.ts'
export { undo as undoAction } from './actions/undo.ts'
export { upload as uploadAction } from './actions/upload.ts'
export { createReply } from './define/create-reply.ts'
export { downloadReply } from './define/download-reply.ts'
export { fetchReply } from './define/fetch-reply.ts'
export { LocalSession, type EditCommand, type SessionHost, type SessionEvent } from './changes/local-session.ts'

import { clientFor, type ActionClientFactory } from './define/action-client.ts'
export type { PreparedAction } from './define/action-client.ts'
export const actionClient: ActionClientFactory<typeof actions> = (send) => clientFor(actions, send)
export type OfficeActionClient = ReturnType<typeof actionClient>
