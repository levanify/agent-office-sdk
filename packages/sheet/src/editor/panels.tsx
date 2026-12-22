import type { FormatRecorder } from './format-recorder.ts'
import { RecorderPanel } from './recorder-panel.tsx'
import type { ReactNode } from 'react'
import { Panel, usePart } from '@office/draw/editor'
import { ChecksPanel } from './checks-panel.tsx'
import { CommentsPanel } from './comments-panel.tsx'
import { DrawingPanel } from './drawing-panel.tsx'
import { FilesPanel } from './files-panel.tsx'
import { FindPanel } from './find-panel.tsx'
import { FormatPanel } from './format-panel.tsx'
import { pressedInPanel } from './grid-keys.ts'
import { NamesPanel } from './names-panel.tsx'
import { PagePanel } from './page-panel.tsx'
import type { Open } from './panel-fields.tsx'
import { InputPanel, RulesPanel } from './rules-panel.tsx'
import type { PanelName } from './sheet-view.ts'
import { TablesPanel } from './tables-panel.tsx'
import { TracePanel } from './trace-panel.tsx'

const titles: Readonly<Record<PanelName, string>> = {
  format: 'Format cells',
  rules: 'Conditional formats',
  input: 'Rules for typing',
  names: 'Names',
  find: 'Find and replace',
  comments: 'Comments and notes',
  trace: 'Trace a cell',
  checks: 'Check the sheet',
  page: 'Page setup',
  drawing: 'Chart or picture',
  tables: 'Tables',
  files: 'Links and sources',
}
function Inside({ view, name }: Open & { readonly name: PanelName }): ReactNode {
  switch (name) {
    case 'format':
      return <FormatPanel view={view} />
    case 'rules':
      return <RulesPanel view={view} />
    case 'input':
      return <InputPanel view={view} />
    case 'names':
      return <NamesPanel view={view} />
    case 'find':
      return <FindPanel view={view} />
    case 'comments':
      return <CommentsPanel view={view} />
    case 'trace':
      return <TracePanel view={view} />
    case 'checks':
      return <ChecksPanel view={view} />
    case 'drawing':
      return <DrawingPanel view={view} />
    case 'tables':
      return <TablesPanel view={view} />
    case 'files':
      return <FilesPanel view={view} />
    case 'page':
      return <PagePanel view={view} />
  }
}
export function Panels({ view, recorder }: Open & { readonly recorder: FormatRecorder }): ReactNode {
  const name = usePart(view.followers, 'state', () => view.panel)
  return name === undefined ? null : (
    <div
      data-round="bar"
      className="ao-panel-room"
      onKeyDown={(event) => {
        pressedInPanel(view, event)
      }}
    >
      <Panel
        title={titles[name]}
        onClose={() => {
          view.openPanel(undefined)
        }}
      >
        {name === 'format' ? <RecorderPanel view={view} recorder={recorder} /> : null}
        <Inside key={name} view={view} name={name} />
      </Panel>
    </div>
  )
}
