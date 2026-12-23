import type { ReactNode } from 'react'
import { Panel, usePart } from '@office/draw/editor'
import { ChecksPanel } from './checks-panel.tsx'
import { pressedInPanel } from './doc-keys.ts'
import type { PanelName } from './doc-view.ts'
import { EdgesPanel } from './edges-panel.tsx'
import { FindPanel } from './find-panel.tsx'
import { ListTasks } from './list-tasks.tsx'
import { OutlinePanel } from './outline-panel.tsx'
import { PagePanel } from './page-panel.tsx'
import type { Open } from './panel-fields.tsx'
import { ParagraphPanel } from './paragraph-panel.tsx'
import { PicturePanel } from './picture-panel.tsx'
import { ChangesPanel } from './changes-panel.tsx'
import { CommentsPanel, LinksPanel, SourcesPanel } from './review-panels.tsx'
import { StylesPanel } from './styles-panel.tsx'
import { NotesPanel } from './notes-panel.tsx'
import { TablePanel } from './table-panel.tsx'
import { UnmarkedAdvice } from './unmarked-typing.tsx'

const titles: Readonly<Record<PanelName, string>> = {
  styles: 'Styles',
  paragraph: 'Paragraph',
  outline: 'Outline',
  find: 'Find and replace',
  comments: 'Comments',
  changes: 'Tracked changes',
  links: 'Linked numbers',
  sources: 'Sources',
  checks: 'Check the document',
  page: 'Page and sections',
  edges: 'Header, footer and page numbers',
  table: 'Table',
  picture: 'Picture',
  notes: 'Footnotes',
}
function Inside({ view, name }: Open & { readonly name: PanelName }): ReactNode {
  switch (name) {
    case 'styles':
      return <StylesPanel view={view} />
    case 'paragraph':
      return (
        <>
          <ListTasks view={view} />
          <ParagraphPanel view={view} />
        </>
      )
    case 'outline':
      return <OutlinePanel view={view} />
    case 'find':
      return <FindPanel view={view} />
    case 'comments':
      return <CommentsPanel view={view} />
    case 'changes':
      return (
        <>
          <UnmarkedAdvice view={view} />
          <ChangesPanel view={view} />
        </>
      )
    case 'links':
      return <LinksPanel view={view} />
    case 'sources':
      return <SourcesPanel view={view} />
    case 'checks':
      return <ChecksPanel view={view} />
    case 'page':
      return <PagePanel view={view} />
    case 'edges':
      return <EdgesPanel view={view} />
    case 'table':
      return <TablePanel view={view} />
    case 'picture':
      return <PicturePanel view={view} />
    case 'notes':
      return <NotesPanel view={view} />
  }
}
export function Panels({ view }: Open): ReactNode {
  const name = usePart(view.followers, 'state', () => view.panel),
    chart = usePart(view.followers, 'state', () => view.lookShown.chart)
  return name === undefined ? null : (
    <div
      data-round="bar"
      className="ao-panel-room"
      onKeyDown={(event) => {
        pressedInPanel(view, event)
      }}
    >
      <Panel
        title={name === 'picture' && chart ? 'Chart' : titles[name]}
        onClose={() => {
          view.openPanel(undefined)
        }}
      >
        <Inside key={name} view={view} name={name} />
      </Panel>
    </div>
  )
}
