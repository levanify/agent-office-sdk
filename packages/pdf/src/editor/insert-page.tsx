import { WidgetEditor } from './widget-editor.tsx'
import { ReviewControls } from './review-controls.tsx'
import { FormEditor } from './form-editor.tsx'
import { BatesEditor } from './bates-editor.tsx'
import { WatermarkEditor } from './watermark-editor.tsx'
import { RunningEditor } from './running-editor.tsx'
import { PdfFiles } from './pdf-files.tsx'
import { ArrangePages, offersArrangement } from './arrange-pages.tsx'
import type { FileHost } from '@office/core'
import { useRead } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import { z } from 'zod'
import type { PdfDocument } from '../model/pdf-document.ts'

const selected = z.object({ revision: z.int(), outline: z.array(z.object({ id: z.string() })) })
type Host = FileHost<PdfDocument>
function Blank({
  host,
  place,
  revision,
  ready,
}: {
  readonly host: Host
  readonly place: string
  readonly revision: number
  readonly ready: boolean
}): ReactNode {
  const [width, setWidth] = useState('612')
  const [height, setHeight] = useState('792')
  const [angle, setAngle] = useState('0')
  const [start, first] = useState(false)
  const [error, report] = useState<string>()
  const [shown, display] = useState(false)
  const [loading, load] = useState(false)
  const submit = async () => {
    load(true)
    try {
      const result = await host.ask('fetch', { id: host.view().id, what: 'outline', place }, selected)
      const anchor = result.outline[0]
      if (result.revision !== revision || anchor === undefined)
        throw Error('This page has changed. Choose a page again.')
      const problem = host.edit(
        [
          {
            edit: 'insertPage',
            after: start ? null : anchor.id,
            size: { width: Number(width), height: Number(height) },
            rotation: Number(angle),
          },
        ],
        'Insert PDF page',
        revision,
      )
      report(problem?.refusal.message)
      if (problem === undefined) display(false)
    } catch (reason) {
      report(reason instanceof Error ? reason.message : 'Could not insert this page.')
    } finally {
      load(false)
    }
  }
  return (
    <>
      <button type="button" aria-expanded={shown} onClick={() => display(!shown)} disabled={loading || !ready}>
        Insert page
      </button>
      {shown ? (
        <form
          aria-label="Insert blank page"
          onSubmit={(event) => {
            event.preventDefault()
            void submit()
          }}
        >
          <label>
            Insert{' '}
            <select
              value={start ? 'start' : 'after'}
              onChange={(event) => first(event.currentTarget.value === 'start')}
            >
              <option value="after">after this page</option>
              <option value="start">at the beginning</option>
            </select>
          </label>
          <label>
            Page width{' '}
            <input
              type="number"
              min={1}
              max={14400}
              required
              value={width}
              onChange={(e) => setWidth(e.currentTarget.value)}
            />
          </label>{' '}
          pt
          <label>
            Page height{' '}
            <input
              type="number"
              min={1}
              max={14400}
              required
              value={height}
              onChange={(e) => setHeight(e.currentTarget.value)}
            />
          </label>{' '}
          pt
          <label>
            Page rotation{' '}
            <select value={angle} onChange={(e) => setAngle(e.currentTarget.value)}>
              {[0, 90, 180, 270].map((value) => (
                <option key={value} value={value}>
                  {value}°
                </option>
              ))}
            </select>
          </label>
          <button type="submit" disabled={loading || !ready}>
            Add blank page
          </button>
          {error === undefined ? null : <span role="alert">{error}</span>}
        </form>
      ) : null}
    </>
  )
}

export function PageControls({ host, place }: { readonly host: Host; readonly place: string }): ReactNode {
  const { canUndo, canRedo, role, ready, revision, hasFields } = useRead(host, (v) => ({
    role: v.role,
    hasFields: v.reader.hasFields,
    canUndo: v.canUndo,
    canRedo: v.canRedo,
    ready: v.connected && v.waiting === 0,
    revision: v.revision,
  }))
  const editor = role === 'editor' || role === 'owner'
  const fields = hasFields ? (
    <FormEditor host={host} revision={revision} ready={ready} editable={editor && host.canDo?.('fill') === true} />
  ) : null
  const history = (
    <>
      {' '}
      <button
        type="button"
        disabled={!canUndo || !ready}
        onClick={() => {
          void host.undo()
        }}
      >
        Undo
      </button>
      <button
        type="button"
        disabled={!canRedo || !ready}
        onClick={() => {
          void host.redo()
        }}
      >
        Redo
      </button>
    </>
  )
  const review = <ReviewControls key={place} host={host} revision={revision} place={place} />
  if (!editor)
    return (
      <>
        {fields}
        {review}
        {role === 'commenter' && host.canDo?.('replyAnnotation') ? history : null}
      </>
    )
  const arrange = offersArrangement(host)
  const insert = host.canDo?.('insertPage')
  const files = <PdfFiles host={host} ready={ready} key={'files/' + revision} revision={revision} />
  if (
    !arrange &&
    !host.canDo?.('formField') &&
    !host.canDo?.('fill') &&
    !host.canDo?.('bates') &&
    !host.canDo?.('watermark') &&
    !host.canDo?.('pageFurniture') &&
    !insert &&
    !host.canDo?.('replyAnnotation') &&
    !host.canDo?.('reviewAnnotation') &&
    !host.canDo?.('insertImage') &&
    !host.canDo?.('setImageBounds') &&
    !host.canDo?.('ink') &&
    !host.canDo?.('stamp') &&
    !host.canDo?.('highlight') &&
    !host.canDo?.('underline') &&
    !host.canDo?.('strike') &&
    !host.canDo?.('imageCrop') &&
    !host.canDo?.('imageOrder') &&
    !host.canDo?.('imageRotation') &&
    !host.canDo?.('setBookmarks') &&
    !host.canDo?.('setLinkTarget') &&
    !host.canDo?.('setLayer') &&
    !host.canDo?.('editText') &&
    !host.canDo?.('replaceText') &&
    !host.canDo?.('setTextBox') &&
    !host.canDo?.('setTextStyle') &&
    !host.canDo?.('setTextBounds') &&
    !host.canDo?.('setPdfLink')
  )
    return (
      <>
        {fields}
        {files}
      </>
    )
  return (
    <>
      {host.canDo?.('formField') ? (
        <WidgetEditor
          hasFields={hasFields === true}
          key={'design/' + revision}
          host={host}
          place={place}
          revision={revision}
          ready={ready}
        />
      ) : null}
      {fields}
      {review}
      {files}
      {host.canDo?.('bates') ? (
        <BatesEditor key={'bates/' + revision} host={host} revision={revision} place={place} ready={ready} />
      ) : null}
      {host.canDo?.('watermark') ? (
        <WatermarkEditor key={'mark/' + revision} host={host} revision={revision} place={place} ready={ready} />
      ) : null}
      {host.canDo?.('pageFurniture') ? (
        <RunningEditor key={'running/' + revision} host={host} revision={revision} place={place} ready={ready} />
      ) : null}
      {arrange ? (
        <ArrangePages key={'arrange/' + place + revision} host={host} place={place} revision={revision} ready={ready} />
      ) : null}
      {insert ? <Blank key={place + revision} host={host} place={place} revision={revision} ready={ready} /> : null}
      {history}
    </>
  )
}
