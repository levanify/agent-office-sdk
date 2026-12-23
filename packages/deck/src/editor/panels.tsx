import { DesignPanel } from './design-panel.tsx'
import { ThemePanel } from './theme-panel.tsx'
import { TableStylePanel } from './table-style-panel.tsx'
import { TableGridPanel } from './table-grid-panel.tsx'
import { InsertModelView, ModelViewPanel } from './model-view-panel.tsx'
import { MediaPanel } from './media-panel.tsx'
import { MoviePanel } from './movie-panel.tsx'
import { ObjectPanel } from './object-panel.tsx'
import { BuildPanel } from './build-panel.tsx'
import { NavigationPanel } from './navigation-panel.tsx'
import type { ReactNode } from 'react'
import { Panel, usePart } from '@office/draw/editor'
import { InsertPolygon, PathPanel } from './path-panel.tsx'
import { DiagramPanel, InsertDiagram } from './diagram-panel.tsx'
import { GradientPanel } from './gradient-panel.tsx'
import { ConnectorPanel } from './connector-panel.tsx'
import { Charted } from './charted.tsx'
import { ChecksPanel } from './checks-panel.tsx'
import type { PanelName } from './deck-view.ts'
import { FindPanel } from './find-panel.tsx'
import type { Open } from './panel-fields.tsx'
import { CommentsPanel, LinksPanel, SourcesPanel } from './review-panels.tsx'
import { PictureEffectsPanel } from './picture-effects-panel.tsx'
import { ShapePanel } from './shape-panel.tsx'
import { pressedInPanel } from './slide-keys.ts'
import { SlidePanel } from './slide-panel.tsx'
import { TablePanel } from './table-panel.tsx'

const titles: Readonly<Record<PanelName, string>> = {
  format: 'Format',
  chart: 'Chart',
  comments: 'Comments',
  sources: 'Sources',
  links: 'Links',
  find: 'Find and replace',
  checks: 'Check the deck',
}
function Format({ view }: Open): ReactNode {
  const shapes = usePart(view.followers, 'state', () => view.look.shapes),
    [first] = shapes
  if (first === undefined)
    return (
      <>
        <ThemePanel view={view} />
        <InsertPolygon view={view} />
        <InsertDiagram view={view} />
        <DesignPanel view={view} />
        <InsertModelView view={view} />
        <SlidePanel view={view} />
        <MediaPanel view={view} />
        <ObjectPanel view={view} />
        <BuildPanel view={view} />
        <MoviePanel view={view} />
      </>
    )
  if (shapes.length > 1)
    return (
      <>
        <PathPanel key={first.id} view={view} />
        <ShapePanel view={view} />
      </>
    )
  return (
    <>
      {first.kind === 'shape' ? <PathPanel key={first.id} view={view} /> : null}
      {first.kind === 'kept' ? <ModelViewPanel view={view} /> : null}
      {first.kind === 'kept' ? <DiagramPanel view={view} /> : null}
      {first.kind === 'kept' ? <ObjectPanel key={'object/' + first.id} view={view} /> : null}
      {first.kind === 'table' ? <TableGridPanel key={first.id} view={view} /> : null}
      {first.kind === 'table' ? <TablePanel view={view} /> : null}
      {first.kind === 'table' ? <TableStylePanel key={'style/' + first.id} view={view} /> : null}
      {first.kind === 'shape' || first.kind === 'text' ? <GradientPanel view={view} /> : null}
      {first.kind === 'line' ? <ConnectorPanel view={view} /> : null}
      {first.kind === 'picture' ? <PictureEffectsPanel view={view} /> : null}
      <BuildPanel key={'build-' + first.id} view={view} />
      <MediaPanel view={view} key={first.id + '-media'} />
      <NavigationPanel view={view} />
      <ShapePanel key={'shape/' + first.id} view={view} />
    </>
  )
}
function Inside({ view, name }: Open & { readonly name: PanelName }): ReactNode {
  switch (name) {
    case 'format':
      return <Format view={view} />
    case 'chart':
      return <Charted view={view} />
    case 'comments':
      return <CommentsPanel view={view} />
    case 'sources':
      return <SourcesPanel view={view} />
    case 'links':
      return <LinksPanel view={view} />
    case 'find':
      return <FindPanel view={view} />
    case 'checks':
      return <ChecksPanel view={view} />
  }
}
export function Panels({ view }: Open): ReactNode {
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
        <Inside key={name} view={view} name={name} />
      </Panel>
    </div>
  )
}
