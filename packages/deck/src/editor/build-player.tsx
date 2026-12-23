import { useState, type ReactNode } from 'react'
import { usePart } from '@office/draw/editor'
import type { MotionPath } from '../model/motion-path.ts'
import type { Build } from '../model/builds.ts'
import type { NavigationAction } from '../model/navigation.ts'
import type { Open } from './panel-fields.tsx'
import { presentedOn } from './presenting.ts'
import { PlaybackLinks } from './playback-links.tsx'
import { BuildPlayback } from './build-playback.ts'
import type { Arrival } from './morph-playback.ts'
interface Player extends Open {
  readonly arrival: Arrival | undefined
  readonly paths: readonly MotionPath[]
  readonly slide: string
  readonly builds: readonly Build[]
  readonly follow: (action: NavigationAction) => void
}
export function BuildPlayer({ view, slide, builds, paths, follow, arrival }: Player): ReactNode {
  const [{ clock, mount, show }] = useState(() => {
    const clock = new BuildPlayback(builds, paths, view.deck.size, arrival)
    return { clock, mount: clock.mount, show: presentedOn(view, slide, clock) }
  })
  const at = usePart(clock.followers, 'frame', () => clock.at)
  const playing = usePart(clock.followers, 'frame', () => clock.playing)
  return (
    <>
      <canvas tabIndex={-1} ref={show} aria-hidden="true" />
      <PlaybackLinks view={view} slide={slide} follow={follow} clock={clock} />
      <div
        ref={mount}
        role="group"
        aria-label="Slide builds"
        style={{
          position: 'absolute',
          bottom: 12,
          left: '50%',
          transform: 'translateX(-50%)',
          display: at < 0 || clock.length === 0 ? 'none' : 'flex',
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
          if (event.key !== 'Escape') event.stopPropagation()
        }}
      >
        <button type="button" onClick={() => (playing ? clock.seek(at) : clock.play())}>
          {playing ? 'Pause builds' : at >= clock.length ? 'Replay builds' : 'Play builds'}
        </button>
        <input
          type="range"
          aria-label="Build position in milliseconds"
          value={at}
          min={0}
          max={clock.length}
          step={1}
          onKeyDown={(event) => {
            if (event.key === 'Home' || event.key === 'End') {
              event.preventDefault()
              clock.seek(event.key === 'Home' ? 0 : clock.length)
            }
          }}
          onChange={(event) => clock.seek(event.currentTarget.valueAsNumber)}
        />
        <output>
          {at} / {clock.length} ms
        </output>
      </div>
    </>
  )
}
