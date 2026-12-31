# Functions of the catalogue that no test caught when they were broken

[catalogue.json](../../catalogue.json) lists 743 functions, each with a test. On 31 December 2026 each function was broken on purpose. For the 82 here, none of the tests that we tried failed, so their test reaches them and does not yet guard them.

| Package | Functions |
| --- | --- |
| `@office/core` | `defineEditLike`, `editThrough`, `inverseThrough` |
| `@office/ooxml` | `contentsOf`, `needsPassword`, `sizesIn`, `wrongNumber` |
| `@office/draw` | `FontBook`, `NumberFormats`, `OpenedPicture`, `PagePainter`, `ParagraphCache`, `advanceAt`, `chartsIn`, `errorRanges`, `geometryIn`, `isDateFormat`, `isInsideSign`, `isNotForAll`, `isNothing`, `keptAround`, `linkedWords`, `linksThere`, `partOf`, `readAround`, `sameText`, `sourceCheck`, `strokeOf`, `transformIn`, `typedFromOld`, `whyNotChartStep` |
| `@office/draw/editor` | `BarGap`, `ChooseFiles`, `Empty`, `Followers`, `LastDraft`, `MenuItems`, `NamesShown`, `OfflineWord`, `OtherCarets`, `Over`, `PageFonts`, `Said`, `WaysToPaste`, `WritingBox`, `WritingPointer`, `addressOfCopied`, `bringIntoView`, `copiedCellsIn`, `fullScreen`, `goRound`, `isOurCopy`, `leavesMenu`, `movieFrames`, `nothingHasKeys`, `onPage`, `rememberCopy`, `rememberInTab`, `slowly`, `sourceOf`, `surfaceOf`, `tabPreference`, `tableInHtml`, `takeKeys`, `usePartOfFile`, `withoutLastMark`, `writingElsewhere` |
| `@office/sheet` | `Merges`, `cellsWritten`, `contentIn`, `signedBy` |
| `@office/deck` | `signedBy` |
| `@office/doc` | `halvesOf`, `leftUnmarked`, `mergeProblem`, `signedBy` |
| `@office/pdf` | `loadPdfium`, `pdfCopies` |
| `@office/server` | `WorkerPool`, `createServer`, `pdfReading`, `serve` |
