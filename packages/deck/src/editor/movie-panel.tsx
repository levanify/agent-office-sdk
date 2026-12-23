import { useState, type ReactNode } from 'react'
import { Chosen, Entry, Part, Press, usePartOfFile } from '@office/draw/editor'
import { moviePlan } from '../model/movie-plan.ts'
import { movieJob, type MovieState } from './movie-job.ts'
import type { MovieChoice } from './movie-render.ts'
import type { Open } from './panel-fields.tsx'

const lines = [
  { value: '720', says: '720 lines', lines: 720 },
  { value: '1080', says: '1080 lines', lines: 1080 },
] as const
const speeds = [
  { value: '24', says: '24 frames a second', speed: 24 },
  { value: '30', says: '30 frames a second', speed: 30 },
  { value: '60', says: '60 frames a second', speed: 60 },
] as const
export function MoviePanel({ view }: Open): ReactNode {
  const [size, setSize] = useState('720'),
    [speed, setSpeed] = useState('30'),
    [still, setStill] = useState('5'),
    [state, update] = useState<MovieState>({ step: 'idle', said: '' }),
    [job] = useState(() => movieJob(view, update))
  const seconds = Number(still),
    fits = still.trim() !== '' && Number.isInteger(seconds) && seconds >= 1 && seconds <= 60
  const about = usePartOfFile(view.host, ({ reader }) => {
    const { durationMs, waits, parts } = moviePlan(reader, (fits ? seconds : 5) * 1000)
    return `${parts.length} ${parts.length === 1 ? 'slide' : 'slides'}, ${(durationMs / 1000).toFixed(1)} seconds|${waits}`
  })
  const may = usePartOfFile(view.host, () => view.canEdit)
  if (!may) return null
  const [length = '', waits = '0'] = about.split('|')
  const start = (): void => {
    const choice: MovieChoice = {
      lines: lines.find((l) => l.value === size)?.lines ?? 720,
      framesPerSecond: speeds.find((s) => s.value === speed)?.speed ?? 30,
      stillSeconds: seconds,
    }
    job.start(choice)
  }
  return (
    <Part title="Movie">
      <div ref={job.mount}>
        <Chosen says="Movie size" value={size} options={lines} onChoose={setSize} />
        <Chosen says="Movie speed" value={speed} options={speeds} onChoose={setSpeed} />
        <Entry says="Seconds for slides without a time" kind="number" value={still} onChange={setStill} />
        <p>{fits ? length : 'Choose 1 to 60 whole seconds'}</p>
        <p>The movie is made in this browser. An agent cannot make one.</p>
        {waits === '0' ? null : <p>Clips and paths that wait for a click stay still in the movie.</p>}
        {state.step === 'working' ? (
          <>
            <progress aria-label="Movie progress" value={state.share} max={1} />
            <Press says="Stop the movie" onPress={job.cancel} />
          </>
        ) : (
          <Press says="Save as a movie" off={!fits} onPress={start} />
        )}
        <p role="status" aria-label="Movie status">
          {state.step === 'idle' ? state.said : ''}
        </p>
      </div>
    </Part>
  )
}
