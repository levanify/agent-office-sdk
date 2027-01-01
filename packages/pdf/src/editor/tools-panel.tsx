import type { Effect } from 'effect'
import { Panel } from '@office/draw/editor'
import type { ReactNode } from 'react'
import { Bookmarks } from './bookmarks.tsx'
import type { Desk } from './desk.ts'
import type { Highlight } from './find-text.tsx'
import { ImageControls, type placements } from './image-controls.tsx'
import { InsertPicture } from './image-placement.tsx'
import { ImportedText } from './import-controls.tsx'
import { PageControls } from './insert-page.tsx'
import { LayerControls } from './layer-controls.tsx'
import { usePageLinks } from './page-links.tsx'
import type { Area } from './page-reads.ts'
import { StampTools } from './stamp-tools.tsx'
import { StoryControls } from './story-controls.tsx'

type Art = Effect.Success<ReturnType<typeof placements>>
interface Props {
  readonly desk: Desk
  readonly page: number
  readonly place: string
  readonly revision: number
  readonly art: Art
  readonly picked: string
  readonly pick: (id: string) => void
  readonly preview: (place: string) => void
  readonly match: (match: Highlight | undefined) => void
  readonly stamping: (box: Area | undefined) => void
  readonly close: () => void
}

function LinkTools({ desk, place }: Pick<Props, 'desk' | 'place'>): ReactNode {
  return usePageLinks(desk.host, place).controls
}

function SimpleTools({ desk, page, place, revision, art, picked, pick, preview, match }: Props): ReactNode {
  const { host } = desk
  return (
    <>
      <ImportedText host={host} revision={revision} page={page} select={match} />
      <LayerControls host={host} revision={revision} place={place} preview={preview} />
      <StoryControls host={host} page={page} revision={revision} />
      <InsertPicture key={`${page}:${revision}`} host={host} revision={revision} page={page} />
      {art === undefined ? null : (
        <ImageControls
          page={page}
          host={host}
          images={art.images}
          revision={art.revision}
          selected={picked}
          select={pick}
        />
      )}
    </>
  )
}

export function ToolsPanel(props: Props): ReactNode {
  const { desk, page, place, revision, stamping, close } = props
  return (
    <Panel title="PDF tools" onClose={close}>
      <div className="pdf-tools">
        <Bookmarks host={desk.host} revision={revision} count={desk.count} turn={desk.view.goTo} />
        {desk.isOrdinary ? null : <SimpleTools {...props} />}
        <LinkTools key={`${place} ${revision}`} desk={desk} place={place} />
        <StampTools key={page} desk={desk} page={page} show={stamping} />
        <PageControls host={desk.host} place={place} isSimple={!desk.isOrdinary} />
      </div>
    </Panel>
  )
}
