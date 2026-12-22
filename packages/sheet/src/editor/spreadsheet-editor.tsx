import { FormatRecorder } from './format-recorder.ts'
import { RecordingStatus } from './recorder-panel.tsx'
import { useId, useState, type ReactNode } from 'react'
import type { FileHost } from '@office/core'
import type { FontBook } from '@office/draw'
import { usePart, goRound, QuestionRoom } from '@office/draw/editor'
import type { WorkbookReader } from '../model/workbook.ts'
import { ContextMenus } from './context-menus.tsx'
import { FormulaBar } from './formula-bar.tsx'
import { GridArea } from './grid-area.tsx'
import { GridPaint } from './grid-paint.ts'
import { Dialogs } from './dialogs.tsx'
import { Panels } from './panels.tsx'
import { followSelection } from './protected-focus.ts'
import { Questions } from './questions-shown.tsx'
import { SheetPictures } from './sheet-pictures.ts'
import { SheetTabs } from './sheet-tabs.tsx'
import { SheetView } from './sheet-view.ts'
import { StatusLine } from './status-line.tsx'
import { Toolbar } from './toolbar.tsx'
import { Field, Help } from './typing-field.tsx'

export interface SpreadsheetEditorInput {
  readonly host: FileHost<WorkbookReader>
  readonly fonts: FontBook
  readonly place?: string
}
function openView({ host, fonts, place }: SpreadsheetEditorInput): SheetView {
  const pictures = new SheetPictures()
  const grid = new GridPaint(pictures)
  return new SheetView(
    host,
    fonts,
    (view, canvas, panes) => {
      grid.draw(view, canvas, panes)
      pictures.afterPaint(view, canvas.ownerDocument, panes)
    },
    pictures,
    place,
  )
}
function Opened(input: SpreadsheetEditorInput): ReactNode {
  const [recorder] = useState(() => new FormatRecorder()),
    [view] = useState(() => openView({ ...input, host: recorder.observe(input.host) })),
    grid = usePart(view.followers, 'state', () => view.sheet.parts.chartTab !== true),
    id = useId(),
    [root] = useState(() => (element: HTMLDivElement) => {
      const close = view.root(element)
      followSelection(view)
      return close
    })
  return (
    <div
      ref={root}
      className="ao ao-sheet"
      onKeyDown={(event) => {
        goRound(event, view.takeKeys)
      }}
    >
      <Toolbar view={view} />
      {grid ? <FormulaBar view={view} /> : null}
      <div className="ao-sheet-middle">
        <GridArea view={view} id={id} />
        <Panels view={view} recorder={recorder} />
      </div>
      <div className="ao-sheet-foot">
        <SheetTabs view={view} />
        {grid ? (
          <>
            <RecordingStatus view={view} recorder={recorder} />
            <StatusLine view={view} />
          </>
        ) : null}
      </div>
      {grid ? <Field view={view} id={id} /> : null}
      {grid ? <Help view={view} id={id} /> : null}
      <ContextMenus view={view} />
      <QuestionRoom keysAfterwards={view.keysAfterQuestion}>
        <Dialogs view={view} />
        <Questions view={view} />
      </QuestionRoom>
    </div>
  )
}
export function SpreadsheetEditor({ host, fonts, place }: SpreadsheetEditorInput): ReactNode {
  return <Opened key={host.view().id} host={host} fonts={fonts} {...(place === undefined ? {} : { place })} />
}
