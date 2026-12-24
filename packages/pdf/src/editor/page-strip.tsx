import { isRefusal } from '@office/core'
import { bringIntoView, scrolledTo, IconPress, Menu, usePart } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import { pdfThumbnail } from '../model/page-request.ts'
import { canEdit, send, type Desk } from './desk.ts'

const rowHeight = 168
const ahead = 3

function Thumbnail({ desk, page }: { readonly desk: Desk; readonly page: number }): ReactNode {
  const request = pdfThumbnail({ page, size: 220 })
  const place = isRefusal(request) ? `page ${page}` : request.place
  const { value, error } = usePart(desk.reads.extraPictures, place, () => desk.reads.extraPictures.read(place))
  if (value !== undefined) return <img alt="" src={`data:image/png;base64,${value.picture}`} />
  return <span title={error}>{error === undefined ? '…' : 'No preview'}</span>
}

function PageActions({ desk, page }: { readonly desk: Desk; readonly page: number }): ReactNode {
  const { sheets, view, count } = desk
  const sheet = sheets[page - 1]
  if (sheet === undefined || !canEdit(desk, 'rotatePages')) return null
  const { id, arrangement, width, height } = sheet
  const isTurned = arrangement.angle % 180 !== 0
  const blank = { width: Math.round(isTurned ? height : width), height: Math.round(isTurned ? width : height) }
  const move = (before: string | null, to: number): void => {
    if (send(desk, 'Move a PDF page', [{ edit: 'movePages', ids: [id], before }])) view.goTo(to)
  }
  return (
    <div className="pdf-strip-tools" role="toolbar" aria-label={`Page ${page}`}>
      <IconPress
        says="Turn page"
        icon="rotate"
        onPress={() =>
          send(desk, 'Turn a PDF page', [{ edit: 'rotatePages', ids: [id], angle: (arrangement.angle + 90) % 360 }])
        }
      />
      <IconPress
        says="Add a blank page after this one"
        icon="plus"
        onPress={() =>
          send(desk, 'Insert PDF page', [{ edit: 'insertPage', after: id, size: blank, rotation: arrangement.angle }])
        }
      />
      <IconPress
        says="Delete page"
        icon="bin"
        off={count < 2}
        onPress={() =>
          send(desk, 'Delete a PDF page', [{ edit: 'deletePages', ids: [id], destinationPolicy: 'reject' }])
        }
      />
      <Menu
        says="Move page"
        icon="more"
        items={[
          { says: 'Move up', icon: 'up', off: page < 2, onPress: () => move(sheets[page - 2]?.id ?? null, page - 1) },
          {
            says: 'Move down',
            icon: 'down',
            off: page >= count,
            onPress: () => move(sheets[page + 1]?.id ?? null, page + 1),
          },
          { says: 'Move to the start', off: page < 2, onPress: () => move(sheets[0]?.id ?? null, 1) },
          { says: 'Move to the end', off: page >= count, onPress: () => move(null, count) },
        ]}
      />
    </div>
  )
}

export function PageStrip({ desk, page }: { readonly desk: Desk; readonly page: number }): ReactNode {
  const { count, view, sheets } = desk
  const [top, scrolled] = useState(0)
  const [dragged, drag] = useState<number>()
  const first = Math.floor(top / rowHeight) + 1 - ahead
  const last = first + 6 + 2 * ahead
  const drop = (before: number): void => {
    const id = sheets[(dragged ?? 0) - 1]?.id
    drag(undefined)
    if (id === undefined || before === dragged || before === (dragged ?? 0) + 1) return
    send(desk, 'Move a PDF page', [{ edit: 'movePages', ids: [id], before: sheets[before - 1]?.id ?? null }])
  }
  return (
    <>
      <PageActions desk={desk} page={page} />
      <nav
        className="pdf-previews"
        aria-label="Page previews"
        onScroll={(event) => {
          const next = Math.floor(scrolledTo(event.currentTarget).y / rowHeight) * rowHeight
          if (next !== top) scrolled(next)
        }}
      >
        {Array.from({ length: count }, (_, i) => i + 1).map((number) => (
          <button
            key={number}
            ref={number === page ? bringIntoView : undefined}
            type="button"
            draggable={canEdit(desk, 'movePages')}
            aria-label={`Show page ${number}`}
            aria-current={number === page ? 'page' : undefined}
            onClick={() => view.goTo(number)}
            onDragStart={() => drag(number)}
            onDragOver={(event) => {
              if (dragged !== undefined) event.preventDefault()
            }}
            onDrop={() => drop(dragged !== undefined && number > dragged ? number + 1 : number)}
          >
            {number >= first && number <= last ? <Thumbnail desk={desk} page={number} /> : <span>…</span>}
            <span>{number}</span>
          </button>
        ))}
      </nav>
    </>
  )
}
