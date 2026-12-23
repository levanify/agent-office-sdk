import { ChoiceDialog } from './choice-dialog.tsx'
import { useState, type ComponentType, type ReactNode } from 'react'
import type { FileHost } from '@office/core'
import type { FontBook } from '@office/draw'
import { goRound, QuestionRoom, type SheetFrameInput } from '@office/draw/editor'
import type { DocReader } from '../model/doc.ts'
import { BookmarkDialog } from './bookmark-dialog.tsx'
import { EquationDialog } from './equation-dialog.tsx'
import { WordFieldsDialog } from './word-fields-dialog.tsx'
import { FragmentsDialog } from './fragments-dialog.tsx'
import { MergeDialog } from './merge-dialog.tsx'
import { TemplateDialog } from './template-dialog.tsx'
import { SubjectDialog } from './subject-dialog.tsx'
import { CodeDialog } from './code-dialog.tsx'
import { FormDialog } from './form-dialog.tsx'
import { ContextMenus } from './context-menus.tsx'
import { DeskArea } from './desk-area.tsx'
import { DeskPaint } from './desk-paint.ts'
import { Dialogs } from './dialogs.tsx'
import { DocView } from './doc-view.ts'
import { LinkedTable } from './linked-table.tsx'
import { Panels } from './panels.tsx'
import { Questions } from './questions-shown.tsx'
import { StatusLine } from './status-line.tsx'
import { Toolbar, type InsertDialog } from './toolbar.tsx'

export interface DocumentEditorInput {
  readonly host: FileHost<DocReader>
  readonly fonts: FontBook
  readonly place?: string
  readonly sheet?: ComponentType<SheetFrameInput> | undefined
}
function Opened({ host, fonts, place, sheet }: DocumentEditorInput): ReactNode {
  const [view] = useState(() => new DocView(host, fonts, new DeskPaint(), place)),
    { root } = view,
    [insert, setInsert] = useState<InsertDialog>()
  return (
    <div
      ref={root}
      className="ao ao-doc"
      onKeyDown={(event) => {
        goRound(event, view.takeKeys)
      }}
    >
      <Toolbar
        view={view}
        onInsert={(name) => {
          view.writing.writer.settle()
          setInsert(name)
        }}
      />
      <div className="ao-doc-middle">
        <DeskArea view={view} />
        <Panels view={view} />
        {sheet === undefined ? null : <LinkedTable view={view} Sheet={sheet} />}
      </div>
      <StatusLine view={view} />
      <ContextMenus view={view} />
      <QuestionRoom keysAfterwards={view.keysAfterQuestion}>
        <Dialogs view={view} />
        {insert === 'code' ? <CodeDialog view={view} close={() => setInsert(undefined)} /> : null}
        {insert === 'equation' ? <EquationDialog view={view} close={() => setInsert(undefined)} /> : null}
        {insert === 'control' ? <ChoiceDialog view={view} close={() => setInsert(undefined)} /> : null}
        {insert === 'form' ? <FormDialog view={view} close={() => setInsert(undefined)} /> : null}
        {insert === 'bookmark' ? <BookmarkDialog view={view} close={() => setInsert(undefined)} /> : null}
        {insert === 'fields' ? <WordFieldsDialog view={view} close={() => setInsert(undefined)} /> : null}
        {insert === 'slots' ? <TemplateDialog view={view} close={() => setInsert(undefined)} /> : null}
        {insert === 'merge' ? <MergeDialog view={view} close={() => setInsert(undefined)} /> : null}
        {insert === 'fragments' ? <FragmentsDialog view={view} close={() => setInsert(undefined)} /> : null}
        {insert === 'subject' ? <SubjectDialog view={view} close={() => setInsert(undefined)} /> : null}
        <Questions view={view} />
      </QuestionRoom>
    </div>
  )
}
export function DocumentEditor({ host, fonts, place, sheet }: DocumentEditorInput): ReactNode {
  return (
    <Opened key={host.view().id} host={host} fonts={fonts} sheet={sheet} {...(place === undefined ? {} : { place })} />
  )
}
