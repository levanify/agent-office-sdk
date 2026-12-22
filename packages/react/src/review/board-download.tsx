import { type boardPowerPoint } from '@office/board'
import { isRefusal } from '@office/core'
import { Press, Question } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import type { DownloadReady } from '../connection/papers.ts'
import { Wrong } from '../controls/loads.tsx'
import { startDownload } from '../hooks/page.ts'
import { useConnection } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'

interface Root {
  readonly id: string
  readonly label: string
  readonly width: number
  readonly height: number
}
interface Options {
  readonly id: string
  readonly revision: number
  readonly roots: readonly Root[]
  readonly current: string | undefined
  readonly address: typeof boardPowerPoint
}
export function BoardDownload(options: Options): ReactNode {
  const [open, setOpen] = useState(false)
  if (options.roots.length === 0) return null
  return (
    <>
      <Press says="PowerPoint" icon="download" onPress={() => setOpen(true)} />
      {open ? <Slides {...options} leave={() => setOpen(false)} /> : null}
    </>
  )
}

function Slides({ id, revision, roots, current, address, leave }: Options & { readonly leave: () => void }): ReactNode {
  const { papers, follow, finished } = useConnection(),
    work = useWork()
  const [root, setRoot] = useState<string>(),
    [all, setAll] = useState(false),
    [ratio, setRatio] = useState(''),
    [ready, setReady] = useState<DownloadReady>()
  const chosen = roots.find((frame) => frame.id === (root ?? current)) ?? roots[0]
  if (chosen === undefined) return null
  const selected = all ? roots : [chosen]
  const fit = selected.reduce((factor, r) => Math.min(factor, 960 / r.width, 540 / r.height), Infinity)
  const scale = ratio === '' ? Math.min(1, fit) : Number(ratio)
  const ask = address({ frames: selected.map((r) => r.id), scale })
  const error = isRefusal(ask)
    ? ask.message
    : scale > fit
      ? 'Choose a smaller scale to fit every frame on its slide.'
      : undefined
  const prepare = (): void => {
    if (isRefusal(ask) || error !== undefined) return
    work.run(async () => {
      await finished(id)
      const reply = await papers.download(id, ask.format, { place: ask.place })
      follow(reply, () => {
        if (reply.url === undefined) prepare()
        else setReady(reply)
      })
    })
  }
  const stale = ready !== undefined && ready.revision !== revision
  const save = (): void => {
    if (ready?.url === undefined || stale) return
    startDownload(ready.url)
    leave()
  }
  return (
    <Question
      title="Board to PowerPoint"
      onLeave={leave}
      buttons={
        <>
          <Press says="Cancel" look="plain" off={work.busy} onPress={leave} />
          {ready === undefined || stale ? (
            <Press says="Prepare slides" look="main" off={work.busy || error !== undefined} onPress={prepare} />
          ) : (
            <Press says="Download PowerPoint" look="main" onPress={save} />
          )}
        </>
      }
    >
      {work.failure === undefined ? null : <Wrong failure={work.failure} />}
      {stale ? <p role="alert">The Board changed. Prepare a fresh copy.</p> : null}
      {ready === undefined || stale ? (
        <>
          <label>
            Root frame
            <select
              className="ao-input"
              disabled={all || work.busy}
              value={chosen.id}
              onChange={(event) => setRoot(event.currentTarget.value)}
            >
              {roots.map((frame) => (
                <option key={frame.id} value={frame.id}>
                  {frame.label === '' ? frame.id : frame.label}
                </option>
              ))}
            </select>
          </label>
          <label>
            <input
              type="checkbox"
              checked={all}
              disabled={work.busy}
              onChange={(event) => setAll(event.currentTarget.checked)}
            />
            All visible root frames
          </label>
          <p>One slide per visible root in Board order. Objects clipped by their frame become pictures.</p>
          <label>
            Slide points per Board unit
            <input
              className="ao-input"
              type="number"
              min="0"
              step="any"
              value={ratio}
              disabled={work.busy}
              placeholder={String(Math.min(1, fit))}
              onChange={(event) => setRatio(event.currentTarget.value)}
            />
          </label>
          {error === undefined ? null : <p role="alert">{error}</p>}
        </>
      ) : (
        <>
          <p>
            {selected.length === 1 ? 'One slide' : String(selected.length) + ' slides'} ready. The Board stays
            unchanged.
          </p>
          {ready.notExact.map((note) => (
            <p key={note}>{note}</p>
          ))}
          {ready.notes.map((note) => (
            <p key={note}>{note}</p>
          ))}
        </>
      )}
    </Question>
  )
}
