export { TableSource, linkedTable, sourceCheck, sourceDimensions } from './changing/table-source.ts'
export { cellsIn } from './charts/table-place.ts'
export { timeline, Timeline } from './charts/timeline.ts'
export { distributionOf, validBins, type Distribution, type SampleOptions } from './charts/distribution.ts'
export { mekko, type Mekko } from './charts/mekko.ts'
export * from './model/margin.ts'
export { asTheyStand } from './model/file-order.ts'
export { chartNumbers } from './changing/chart-numbers.ts'
export {
  fromLink,
  fromNowhere,
  isAskedFor,
  sourceInWords,
  type SourceKind,
  type TraceStep,
} from './model/trace-step.ts'
export * from './model/drawing.ts'
export type * from './model/seen-part.ts'
export {
  NumberFormats,
  calendarOf,
  formatNumber,
  isDateFormat,
  readFormat,
  type FormatOptions,
  type Formattable,
  type Shown,
} from './locale/number-format.ts'
export { numberColumns } from './locale/number-columns.ts'
export { compareText, lower, proper, sameText, upper } from './locale/letters.ts'
export {
  FontBook,
  fontsAsNeeded,
  loadFonts,
  type OwnFont,
  type TextToShow,
  type ShapedPiece,
} from './fonts/font-book.ts'
export { digitWidth, standInFor, type StandIn } from './fonts/stand-in.ts'
export type { FontFace, FontMetrics } from './fonts/font-face.ts'
export * from './text/paragraph.ts'
export {
  advanceAt,
  placeItems,
  ParagraphCache,
  fullSize,
  type LaidLine,
  type LaidParagraph,
  type TextScale,
} from './text/lay-paragraph.ts'
export { drawText, layoutText, scaleToFit, type PlacedLine, type TextBox, type TextLayout } from './text/lay-text.ts'
export { decorations, drawLine, rectangle } from './text/draw-line.ts'
export { caretAt, placeAt, selectionFrames, type Caret, type TextPlace } from './text/caret.ts'
export { PagePainter, withOpacity } from './paint/page-painter.ts'
export { pageAsSvg, type PictureAsLink } from './paint/page-as-svg.ts'
export type { Canvas, Gradient, PathMaker, Surface } from './paint/canvas.ts'
export { openAnyPicture, OpenedPicture, type PictureTools, type ShownPicture } from './paint/opened-picture.ts'
export {
  mediaIn,
  mostDots,
  openedPictures,
  pagePicture,
  pictureNotes,
  pictureToolsWith,
  type CanvasLibrary,
  type DrawnWith,
  type PictureOfPage,
} from './paint/page-picture.ts'
export { canDraw, pictureKind, type PictureKind } from './pictures/picture-kind.ts'
export {
  coveredOf,
  isEmptyPicture,
  isNotForAll,
  nameForAll,
  KnownPictures,
  ShownPictures,
  showsPictureOrHides,
  type Cut,
  type PictureCutter,
} from './pictures/shown-pictures.ts'
export { withoutMetadata } from './pictures/without-metadata.ts'
export { pictureSize } from './pictures/picture-size.ts'
export { uploadedPicture } from './pictures/uploaded-picture.ts'
export { base64, fromBase64 } from './charts/base64.ts'
export { naturalSize, type NaturalSize } from './pictures/natural-size.ts'
export { effectNotes } from './model/effect-notes.ts'
export { isHiddenObject } from './model/hidden-object.ts'
export { oldPictureLook, pictureLook, type OldPictureLook, type PictureLook } from './pictures/read-recolour.ts'
export { oldPictures, type OldPicture } from './pictures/old-drawing.ts'
export type { Pixels } from './pictures/pixels.ts'
export { cosine, degreesTo, sine, tangent, turned } from './layout/turning.ts'
export { geometryIn } from './layout/geometry-in.ts'
export {
  arcFrom,
  presetShape,
  shapeGeometry,
  shapePath,
  type Adjustments,
  type Connection,
  type PathDefinition,
  type ShapeDefinition,
  type ShapeGeometry,
  type ShapeHandle,
  type ShapeOutline,
} from './layout/shape-path.ts'
export {
  dashLengths,
  linearPaint,
  patternFill,
  radialPaint,
  shadowBehind,
  shadowNote,
  type Dotted,
  type Shadow,
  type Stop,
} from './layout/fills.ts'
export { drawnLine, readLineForm, strokeOf, type LineForm } from './layout/line-form.ts'
export {
  centred,
  intoGroup,
  lying,
  matrixOf,
  outOfGroup,
  placedIn,
  readPlacement,
  turnedPoint,
  upright,
  uprightWords,
  asGroup,
  type GroupPlacement,
  type Placement,
} from './layout/placing.ts'
export { drawPlainShape, partOf, transformIn, type ShapeWork } from './layout/plain-shape.ts'
export {
  withHeads,
  type DrawnHead,
  type Head,
  type HeadKind,
  type HeadSize,
  type LineWithHeads,
} from './layout/arrow-heads.ts'
export { addComment } from './edits/margin/add-comment.ts'
export { replyToComment } from './edits/margin/reply-to-comment.ts'
export { editComment } from './edits/margin/edit-comment.ts'
export { resolveComment } from './edits/margin/resolve-comment.ts'
export { deleteComment } from './edits/margin/delete-comment.ts'
export { linkTo } from './edits/margin/link-to.ts'
export { updateLinks } from './edits/margin/update-links.ts'
export { removeLink } from './edits/margin/remove-link.ts'
export { citeSource } from './edits/margin/cite-source.ts'
export { removeSource } from './edits/margin/remove-source.ts'
export { putMarginBack } from './edits/margin/put-margin-back.ts'
export { mayOpen } from './changing/addresses.ts'
export { endedLinks, EndInput, endReasons, signedNote, typedFromOld } from './changing/ending-links.ts'
export { foundWords, type FoundWords } from './text/found-words.ts'
export { isInsideSign, signAround } from './text/signs.ts'
export { proofLanguages, wordFixes, type ProofLanguage, type WordFix } from './text/word-fixes.ts'
export { linkStatus, readsTheSame, saysTheSame, type LinkStatus } from './changing/following.ts'
export { withoutLost } from './changing/lost-numbers.ts'
export { lostNumber } from './model/lost-number.ts'
export { LinkedNumber, LinkInput, linkFrom, linkReasons, newLink, type LinkAsk } from './changing/linking.ts'
export { citedLater, eachCitedAgain, linksAgain } from './changing/cited-later.ts'
export { deckChartReplies } from './changing/replaced-data.ts'
export { movedLinks, type LinkChange } from './changing/moved-links.ts'
export { ReviewedUpdateInput, UpdateInput, UpdatedLinks, updatedLinks, updateReasons } from './changing/link-updates.ts'
export {
  applyStep as applyChartStep,
  chartFromTable,
  chartReplies,
  chartReply,
  chartsIn,
  chartSigners,
  checkStep as whyNotChartStep,
  stepTouches as chartStepTouches,
  ChartStep,
  type ChartHere,
} from './changing/chart-step.ts'
export { changeMargin, MarginChange, marginTouches } from './changing/margin-changes.ts'
export { At, linksAt, linksThere, noPlace } from './changing/margin-asks.ts'
export { chartKinds, type ChartKind } from './charts/chart-kinds.data.ts'
export { isStock, stockKinds } from './charts/chart-spec.ts'
export { plainChartKinds } from './charts/change-kind.ts'
export { changeBetween, isNothing } from './charts/chart-changes.ts'
export { errorRanges } from './charts/series-analysis.ts'
export { nameOf, shownSeries } from './charts/find-in-chart.ts'
export {
  chartFiles,
  openChart,
  openChartOnSheet,
  overlayId,
  saveChart,
  storedChart,
  workbookId,
  type ChartFiles,
  type PartBeside,
} from './charts/chart-files.ts'
export type { OpenedChart } from './charts/read-chart.ts'
export {
  chartChoice,
  chartGraphic,
  chartGraphicNames,
  chartAround,
  chartPartKind,
  keptAround,
  readAround,
  type AroundChart,
  insteadOfChart,
  withoutWorkbookPointer,
  withWorkbookPointer,
  workbookPointerOf,
} from './charts/chart-graphic.ts'
export { withoutNote } from './charts/block-shell.ts'
export { besideChart, besideIds, besideName, isStyleRelation, styleChange } from './charts/style-parts.ts'
export { openNewerText, openToDraw, savedNumbersOnly } from './charts/newer-charts.ts'
export type { Chart } from './charts/chart.ts'
export type { Value as ChartValue } from './charts/chart-spec.ts'
export { ChartColour } from './charts/looks.ts'
export { withCells } from './charts/placed-cells.ts'
export { faultsIn } from './charts/chart-faults.ts'
export {
  ChartSeat,
  type CellBlock,
  type ChartReader,
  type ChartWriter,
  type HasCharts,
  type WantedSeat,
  type WritesCharts,
} from './charts/has-charts.ts'
export { ChartShelf, shelfContext, seededNumbers } from './changing/chart-shelf.ts'
export { addChart, ChartInput } from './edits/chart/add-chart.ts'
export { addSeries } from './edits/chart/add-series.ts'
export { copyChart } from './edits/chart/copy-chart.ts'
export { moveSeries } from './edits/chart/move-series.ts'
export { removeSeries } from './edits/chart/remove-series.ts'
export { setAxis } from './edits/chart/set-axis.ts'
export { setChartData } from './edits/chart/set-chart-data.ts'
export { setChartStyle } from './edits/chart/set-chart-style.ts'
export { setChartText } from './edits/chart/set-chart-text.ts'
export { setFinanceParts } from './edits/chart/set-finance-parts.ts'
export { setSeries, seriesChange, SeriesInput, SeriesErrors } from './edits/chart/set-series.ts'
export { putChartBack } from './edits/chart/put-chart-back.ts'
export { chartReasons } from './charts/chart.ts'
export { asNewChart, restoreChart } from './edits/chart/restore-chart.ts'
export { addedChart, ChartMade, ChartName, copiedChart } from './changing/charts-made.ts'
export { ChartAt, ChartSize } from './changing/chart-words.ts'
export { chartTargetAt, type ChartTarget, drawChart, type DrawnChart } from './charts/draw-chart.ts'
export { plainTheme, shadeOf, type ChartTheme, type Shade } from './charts/theme-colours.ts'
export { chartInputs, hasRoundedInput, chartSays, type ChartSays } from './charts/chart-says.ts'
export { inShort, linkedWords } from './charts/linked-words.ts'
export type { House } from './charts/defaults.ts'
export { holdsDerived, planOf, type DataPlan, type PlacesAt, type Planned, type PlacesOf } from './charts/data-plan.ts'
export { marker as dataMarker, type DataBlock, type DataCell } from './charts/data-cells.ts'
export { blockOf as dataBlockOf } from './charts/data-formulas.ts'
export { readBlock, type ReadBlock, type ShownCell } from './charts/read-data-plan.ts'
export { fromCells as chartFromCells, onCells as chartOnCells } from './charts/chart-on-cells.ts'
export { foreignFile } from './sdk/foreign-file.ts'
export { OfficeFactory, OfficeSession, type SessionRead } from './sdk/office-session.ts'
export {
  isLocked,
  lockedCopy,
  staysProtected,
  unlocked,
  type FileProtection,
  type OfficeEncryption,
  type ProtectedFile,
  type ProtectionRequest,
} from './sdk/protected-office.ts'
export { passwordEncryption, takesPassword, type PasswordKeeper } from './sdk/password-encryption.ts'
export type { PolicyUse, UsagePolicy, UsageRights, UsageRightsProvider } from './sdk/usage-rights.ts'
export { rankedCategories } from './charts/pareto.ts'
export { movieFile, type MovieTracks } from './movie/mp4-file.ts'
export {
  diagramChanges,
  diagramFields,
  orderedDiagram,
  revisedDiagram,
  type DiagramTree,
} from './model/diagram-tree.ts'
export { diagramDrawing } from './model/diagram-drawing.ts'
export {
  diagramColours,
  diagramData,
  diagramHierarchy,
  diagramLayout,
  diagramLayoutId,
  diagramNamespace,
  diagramStyle,
} from './model/diagram-model.ts'
