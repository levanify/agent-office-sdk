import { useState, type ReactNode } from 'react'
import { mediaPlayer, usePart, useRead } from '@office/draw/editor'
import type { Frame } from '@office/draw'
import { mediaTrack, type Clip } from '../model/media.ts'
import type { MediaTiming } from '../model/media-timing.ts'
import { shapesOn } from '../model/shapes.ts'
import type { SlideEntry } from '../model/slides.ts'
import type { Open } from './panel-fields.tsx'

interface Track {
  readonly clip: Clip
  readonly bytes: Uint8Array
  readonly name: string
  readonly frame: Frame
  readonly bounds: string
  readonly index: number
}
function TrackPlayer({ clip, bytes, name, frame, bounds, index }: Track): ReactNode {
  const [state, update] = useState({ playing: false, time: clip.startMs, cue: '', message: '' })
  const [{ mount, toggle, seek }] = useState(() => mediaPlayer(bytes, clip, update))
  const video = clip.kind === 'video'
  const kind = video ? 'Video' : 'Audio'
  const label = state.playing ? 'Pause ' : 'Play '
  return (
    <>
      <svg
        aria-hidden="true"
        viewBox={bounds}
        style={{ position: 'absolute', inset: 0, width: '100%', height: '100%', pointerEvents: 'none' }}
      >
        {video ? (
          <foreignObject x={frame.x} y={frame.y} width={frame.width} height={frame.height}>
            <video
              playsInline
              preload="auto"
              ref={mount}
              style={{
                width: '100%',
                height: '100%',
                objectFit: 'fill',
                visibility:
                  state.message !== '' || (!state.playing && state.time === clip.startMs) ? 'hidden' : 'visible',
              }}
            />
          </foreignObject>
        ) : null}
        <rect
          x={frame.x}
          y={frame.y}
          width={frame.width}
          height={frame.height}
          fill="transparent"
          pointerEvents="all"
          cursor="pointer"
          onClick={(event) => {
            event.stopPropagation()
            toggle()
          }}
        />
      </svg>
      <div
        role="group"
        aria-label={kind + ' ' + name}
        style={{
          position: 'absolute',
          right: 12,
          top: 12 + index * 58,
          display: 'flex',
          alignItems: 'center',
          gap: 10,
          padding: '8px 12px',
          borderRadius: 8,
          background: '#161b24',
          color: '#fff',
          cursor: 'auto',
        }}
        onClick={(event) => event.stopPropagation()}
        onKeyDown={(event) => {
          if (event.key === ' ' || event.key === 'Enter') event.stopPropagation()
        }}
      >
        {video ? null : <audio ref={mount} preload="auto" />}
        <button type="button" onClick={toggle}>
          {label}
          {name}
        </button>
        <input
          type="range"
          aria-label={'Seek ' + name}
          min={clip.startMs}
          max={clip.endMs}
          value={state.time}
          onChange={(event) => seek(Number(event.currentTarget.value))}
          onKeyDown={(event) => {
            if (event.key !== 'Escape') event.stopPropagation()
          }}
        />
        <span>
          {((state.time - clip.startMs) / 1000).toFixed(1)} / {((clip.endMs - clip.startMs) / 1000).toFixed(1)} s
        </span>
        <span role="status" aria-label={kind + ' bookmark'}>
          {state.message === '' ? state.cue : state.message}
        </span>
      </div>
    </>
  )
}
export function SlideMedia({
  view,
  entry,
  tracks,
}: Open & { readonly entry: SlideEntry; readonly tracks: readonly MediaTiming[] }): ReactNode {
  const canEdit = usePart(view.followers, 'state', () => view.canEdit)
  const page = usePart(view.followers, 'frame', () => view.shown.page(entry))
  const clips = useRead(view.host, ({ reader }) =>
    shapesOn(reader.tree(entry.path)).flatMap((shape) => {
      const track = shape.hidden ? undefined : mediaTrack(reader, shape.element, tracks)
      return track === undefined ? [] : [{ shape, track }]
    }),
  )
  if (!canEdit || tracks.length === 0) return null
  if (page === undefined) return null
  const bounds = '0 0 ' + view.deck.size.width + ' ' + view.deck.size.height
  const controls: ReactNode[] = []
  for (const { shape, track } of clips) {
    const frame = page.spots.find((s) => s.id === shape.id)?.position
    if (frame === undefined) continue
    const index = controls.length
    controls.push(
      <TrackPlayer
        key={JSON.stringify([shape.id, track.clip])}
        clip={track.clip}
        bytes={track.bytes}
        name={shape.name}
        frame={frame}
        bounds={bounds}
        index={index}
      />,
    )
  }
  return controls
}
