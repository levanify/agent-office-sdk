import { isRefusal } from '@office/core'
import { BarGap, IconPress, Menu, usePart, useRead, type MenuEntry } from '@office/draw/editor'
import { printPictures, asked, beginWith, notDone, type Asked } from '@office/draw/editor/effect'
import { useState, type ReactNode } from 'react'
import { Effect, Schema } from 'effect'
import { pdfRender } from '../model/page-request.ts'
import { canEdit, send, type Desk, type Mode } from './desk.ts'
import { upload } from './format-bar.tsx'
import { largestZoom, smallestZoom } from './page-view.ts'
import { PickPicture } from './pick-picture.tsx'
import { MarkColour } from './selection-card.tsx'

const picture = Schema.Struct({ picture: Schema.String })
const zoomStep = 1.25
const zooms = Object.freeze([0.5, 0.75, 1, 1.25, 1.5, 2, 4])

function printAll({ host, count, sheets, report }: Desk): Asked<void> {
  return Effect.gen(function* () {
    const { id, title } = host.view()
    const pages = []
    for (let page = 1; page <= count; page++) {
      report(`Preparing page ${page} of ${count} to print…`)
      const request = pdfRender({ page, scale: 1.5, intent: 'print' })
      if (isRefusal(request)) return yield* notDone(request.message)
      const shown = yield* asked(() => host.ask('fetch', { id, ...request }, picture))
      const { width, height } = sheets[page - 1] ?? { width: 612, height: 792 }
      pages.push({ address: `data:image/png;base64,${shown.picture}`, width, height })
    }
    report(undefined)
    yield* printPictures(title, pages)
  })
}

export function placePicture(desk: Desk, file: File): Asked<void> {
  return Effect.gen(function* () {
    const { view, sheets, choose, choosing } = desk
    const { page } = view.now()
    const { width, height } = sheets[page - 1] ?? { width: 612, height: 792 }
    const bitmap = yield* asked(() => createImageBitmap(file))
    const share = Math.min(1, (width / 2 / bitmap.width) * 1, height / 2 / bitmap.height)
    const size = { width: bitmap.width * share, height: bitmap.height * share }
    bitmap.close()
    const box = { x: (width - size.width) / 2, y: (height - size.height) / 2, ...size }
    const asset = yield* upload(desk, file)
    const { revision } = desk.host.view()
    if (!send(desk, 'Add a picture to a PDF', [{ edit: 'addPagePicture', revision, page, box, asset }])) return
    choosing('edit')
    choose({ kind: 'picture', page, at: { x: box.x + box.width / 2, y: box.y + box.height / 2 } })
  })
}

function PageNumber({ desk, page }: { readonly desk: Desk; readonly page: number }): ReactNode {
  const { count, view } = desk
  const [typed, type] = useState<string>()
  const [isWrong, warn] = useState(false)
  return (
    <form
      noValidate
      className="pdf-page-number"
      onSubmit={(event) => {
        event.preventDefault()
        const next = Number(typed ?? page)
        const isPage = Number.isSafeInteger(next) && next >= 1 && next <= count
        warn(!isPage)
        if (!isPage) return
        type(undefined)
        view.goTo(next)
      }}
    >
      <input
        type="number"
        min={1}
        max={count}
        aria-label="Page number"
        value={typed ?? page}
        onChange={(event) => {
          warn(false)
          type(event.currentTarget.value)
        }}
        onBlur={() => {
          if (!isWrong) type(undefined)
        }}
      />{' '}
      of {count}
      {isWrong ? <span role="alert">Choose a page from 1 to {count}</span> : null}
    </form>
  )
}

function ModeButtons({ desk }: { readonly desk: Desk }): ReactNode {
  const { mode, choosing, report } = desk
  const enter = (next: Mode) => () => choosing(mode === next ? 'select' : next)
  const canWrite = desk.isOrdinary && canEdit(desk, 'editPageText')
  return (
    <>
      <IconPress says="Select" icon="pointer" on={mode === 'select'} onPress={() => choosing('select')} />
      {canWrite ? (
        <>
          <IconPress says="Edit text and pictures" icon="textColour" on={mode === 'edit'} onPress={enter('edit')} />
          <IconPress says="Add text" icon="textBox" on={mode === 'text'} onPress={enter('text')} />
          <PickPicture
            says="Add picture"
            shown="Picture"
            picked={(file) => {
              beginWith(
                placePicture(desk, file),
                () => undefined,
                ({ message }) => report(message),
              )
            }}
          />
        </>
      ) : null}
      {canEdit(desk, 'ink') ? <IconPress says="Draw" icon="pen" on={mode === 'draw'} onPress={enter('draw')} /> : null}
    </>
  )
}

export function ReaderBar({
  desk,
  hasSide,
  hasTools,
  toggle,
  find,
}: {
  readonly desk: Desk
  readonly hasSide: boolean
  readonly hasTools: boolean
  readonly toggle: (part: 'side' | 'tools') => void
  readonly find: ReactNode
}): ReactNode {
  const { host, view, count, report, markColor, setMarkColor } = desk
  const { page, zoom, fit } = usePart(view, 'view', view.now)
  const travels = usePart(view, 'travels', view.travels)
  const { canUndo, canRedo, ready, role } = useRead(host, (v) => ({
    canUndo: v.canUndo,
    canRedo: v.canRedo,
    ready: v.connected && v.waiting === 0,
    role: v.role,
  }))
  const percent = `${Math.round(zoom * 100)}%`
  const sizes: readonly MenuEntry[] = [
    { says: 'Fit width', on: fit === 'width', onPress: () => view.fitTo('width') },
    { says: 'Fit page', on: fit === 'page', onPress: () => view.fitTo('page') },
    ...zooms.map((size) => ({
      says: `${size * 100}%`,
      lineAbove: size === 0.5,
      on: fit === undefined && Math.abs(size - zoom) < 0.005,
      onPress: () => view.zoomTo(size),
    })),
  ]
  return (
    <div className="ao-bar pdf-bar" role="toolbar" aria-label="PDF pages">
      <IconPress says="Pages and outline" icon="sidebar" on={hasSide} onPress={() => toggle('side')} />
      {role === 'viewer' ? null : (
        <>
          <IconPress says="Undo" icon="undo" off={!canUndo || !ready} onPress={() => void host.undo()} />
          <IconPress says="Redo" icon="redo" off={!canRedo || !ready} onPress={() => void host.redo()} />
        </>
      )}
      <BarGap />
      <ModeButtons desk={desk} />
      {canEdit(desk, 'highlight') ? <MarkColour value={markColor} change={setMarkColor} /> : null}
      <BarGap />
      <IconPress says="Back in PDF" icon="left" off={!travels.includes('back')} onPress={view.goBack} />
      <IconPress says="Forward in PDF" icon="right" off={!travels.includes('forward')} onPress={view.goForward} />
      <IconPress says="Previous page" icon="up" off={page <= 1} onPress={() => view.goTo(page - 1)} />
      <PageNumber desk={desk} page={page} />
      <IconPress says="Next page" icon="down" off={page >= count} onPress={() => view.goTo(page + 1)} />
      <BarGap />
      <IconPress says="Zoom out" icon="minus" off={zoom <= smallestZoom} onPress={() => view.zoomTo(zoom / zoomStep)} />
      <Menu says={`Zoom, ${percent}`} shown={percent} items={sizes} />
      <IconPress says="Zoom in" icon="plus" off={zoom >= largestZoom} onPress={() => view.zoomTo(zoom * zoomStep)} />
      <span className="pdf-bar-room" />
      {find}
      <IconPress
        says="Print"
        icon="print"
        onPress={() => {
          beginWith(
            printAll(desk),
            () => undefined,
            ({ message }) => report(message),
          )
        }}
      />
      <IconPress says="All tools" icon="tools" on={hasTools} onPress={() => toggle('tools')} />
    </div>
  )
}
