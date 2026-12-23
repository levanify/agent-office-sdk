import { useState, type ReactNode } from 'react'
import type { BoardPlacement } from '@office/core'
import { ChooseFiles, Press, Question } from '@office/draw/editor'
import { useConnection, useOffice } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'
import type { Wire } from '../connection/wire.ts'
import { Failure } from '../connection/failure.ts'
import { Wrong } from '../controls/loads.tsx'

interface Selected {
  readonly source: File
  readonly placement: BoardPlacement
}
interface Created {
  readonly id: string
  readonly notes: readonly string[]
}
export function BoardImportPages({ wire }: { readonly wire: Wire }): ReactNode {
  const [open, toggle] = useState(false)
  return open ? (
    <ImportPages wire={wire} close={() => toggle(false)} />
  ) : (
    <Press says="Import pages" onPress={() => toggle(true)} />
  )
}
function ImportPages({ wire, close }: { readonly wire: Wire; readonly close: () => void }): ReactNode {
  const work = useWork(),
    office = useOffice(),
    { library } = useConnection()
  const [title, rename] = useState('')
  const [file, choose] = useState<File>()
  const [mode, setMode] = useState<BoardPlacement['mode']>('backdrop')
  const [number, page] = useState('1')
  const [x, across] = useState('0'),
    [y, down] = useState('0'),
    [scale, zoom] = useState('1')
  const [list, queue] = useState<readonly Selected[]>([])
  const [made, finish] = useState<Created>()
  const placement = { mode, x: Number(x), y: Number(y), scale: Number(scale), page: Number(number) }
  const invalid =
    [x, y, scale, number].some((value) => value.trim() === '' || !Number.isFinite(Number(value))) ||
    placement.scale <= 0 ||
    placement.scale > 16 ||
    placement.page < 1 ||
    !Number.isSafeInteger(placement.page)
  const add = () => {
    if (!file) return
    queue([...list, { placement, source: file }])
    page(String(placement.page + 1))
  }
  const run = () =>
    work.run(async () => {
      const uploads = new Map<File, string>()
      const pages: BoardPlacement[] = []
      let from: string | undefined
      for (const { source, placement } of list) {
        const upload =
          uploads.get(source) ??
          (await wire.sendFile({
            name: source.name,
            size: source.size,
            bytes: async () => new Uint8Array(await source.arrayBuffer()),
          }))
        uploads.set(source, upload)
        from ??= upload
        pages.push(upload === from ? placement : { ...placement, file: upload })
      }
      if (from === undefined) return
      const answer = await wire.calls.act('create', { type: 'board', title: title.trim(), from, boardPages: { pages } })
      if (answer.id === undefined) throw new Failure('invalid', 'No Board was created.')
      finish({ id: answer.id, notes: answer.notes ?? [] })
      await library.refresh()
    })
  return (
    <Question
      title="Import pages"
      onLeave={() => {
        if (!work.busy) close()
      }}
      buttons={
        <>
          <Press says="Close" off={work.busy} onPress={close} />
          {made ? (
            <Press
              says="Open imported Board"
              look="main"
              onPress={() => {
                close()
                office.open(made.id)
              }}
            />
          ) : (
            <Press
              says="Create Board"
              look="main"
              off={work.busy || title.trim() === '' || list.length === 0}
              onPress={run}
            />
          )}
        </>
      }
    >
      {made ? (
        <ul>
          {made.notes.map((note) => (
            <li key={note}>{note}</li>
          ))}
        </ul>
      ) : (
        <>
          <p>
            Create a new Board in your personal workspace. A backdrop is a locked picture. Editable mode converts simple
            text to Board frames and discards styling.
          </p>
          <label>
            Board name
            <input
              className="ao-input"
              value={title}
              disabled={work.busy}
              maxLength={255}
              onChange={(e) => rename(e.currentTarget.value)}
            />
          </label>
          <ChooseFiles
            says="PDF or PowerPoint file"
            shown="Choose a PDF or PowerPoint file"
            accept=".pdf,.pptx"
            off={work.busy}
            chosen={file?.name}
            onFiles={([picked]) => {
              choose(picked)
              page('1')
            }}
          />
          <div className="ao-board-fields">
            <label>
              Page or slide
              <input
                type="number"
                className="ao-input"
                value={number}
                disabled={work.busy}
                min={1}
                onChange={(e) => page(e.currentTarget.value)}
              />
            </label>
            <label>
              Import mode
              <select
                aria-label="Import mode"
                className="ao-input"
                value={mode}
                disabled={work.busy}
                onChange={(e) => setMode(e.currentTarget.value === 'editable' ? 'editable' : 'backdrop')}
              >
                <option value="backdrop">Backdrop</option>
                <option value="editable">Editable text</option>
              </select>
            </label>
          </div>
          <div className="ao-board-fields">
            <label>
              Board X
              <input
                type="number"
                className="ao-input"
                value={x}
                disabled={work.busy}
                onChange={(e) => across(e.currentTarget.value)}
              />
            </label>
            <label>
              Board Y
              <input
                type="number"
                className="ao-input"
                value={y}
                disabled={work.busy}
                onChange={(e) => down(e.currentTarget.value)}
              />
            </label>
            <label>
              Scale
              <input
                type="number"
                className="ao-input"
                value={scale}
                disabled={work.busy}
                min={0}
                max={16}
                step="any"
                onChange={(e) => zoom(e.currentTarget.value)}
              />
            </label>
          </div>
          <Press says="Add placement" off={work.busy || !file || invalid || list.length >= 32} onPress={add} />
          <ol>
            {list.map((item, i) => (
              <li key={i}>
                {item.source.name} · {item.placement.page} · {item.placement.mode} · ({item.placement.x},{' '}
                {item.placement.y}) × {item.placement.scale}
                <Press says="Remove placement" off={work.busy} onPress={() => queue(list.filter((q) => q !== item))} />
              </li>
            ))}
          </ol>
        </>
      )}
      {work.failure ? <Wrong failure={work.failure} /> : null}
    </Question>
  )
}
