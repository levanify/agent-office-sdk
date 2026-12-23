import { useState, type ReactNode } from 'react'
import { Chosen, Entry, Part, Press, usePart, useRead } from '@office/draw/editor'
import { PathPanel } from './motion-path-panel.tsx'
import { canTrigger } from '../model/motion-path.ts'
import { timelineOn, type BuildInput, type BuildPhase } from '../model/builds.ts'
import { shapesOn } from '../model/shapes.ts'
import type { Open } from './panel-fields.tsx'
import { setBuilds } from './raw-edits.ts'

const effects = [
  { value: 'entrance', says: 'Fade in' },
  { value: 'emphasis', says: 'Pulse' },
  { value: 'exit', says: 'Fade out' },
] as const
export function BuildPanel({ view }: Open): ReactNode {
  const look = usePart(view.followers, 'state', () => view.look)
  const [object, chooseObject] = useState(''),
    [phase, choosePhase] = useState<BuildPhase>('entrance')
  const [duration, setDuration] = useState('500'),
    [delay, setDelay] = useState('0')
  const slide = view.entry,
    tree = useRead(view.host, ({ reader }) => (slide === undefined ? undefined : reader.tree(slide.path)))
  if (!view.can('setBuilds') || slide === undefined || look.chosenSlides !== 1) return null
  const timeline = timelineOn(tree)
  if (timeline === undefined)
    return (
      <Part title="Object motion">
        <p>Keep the imported animation in PowerPoint. Editing these effects here is unavailable.</p>
      </Part>
    )
  const { steps, paths } = timeline
  const shapes = shapesOn(tree)
  const choices = shapes
    .filter((s) => !s.hidden)
    .map((s) => ({ value: String(s.id), says: s.name === '' ? s.kind : s.name }))
  if (choices.length === 0) return null
  const selected = choices.some((c) => c.value === object) ? object : (look.shapes[0]?.id ?? choices[0]?.value ?? '')
  const durationMs = Number(duration),
    delayMs = Number(delay)
  const valid =
    Number.isInteger(durationMs) &&
    durationMs >= 2 &&
    durationMs <= 60000 &&
    (phase !== 'emphasis' || durationMs % 2 === 0) &&
    Number.isInteger(delayMs) &&
    delayMs >= 0 &&
    delayMs <= 60000
  const before = steps.map((step) => ({
    at: slide.id + '/' + step.id,
    phase: step.phase,
    durationMs: step.durationMs,
    delayMs: step.delayMs,
  }))
  const save = (builds: readonly BuildInput[]): void => {
    view.edit([setBuilds(slide.id, { builds })], 'Edit slide builds')
  }
  const shift = (index: number, by: number): void => {
    const items = before.slice()
    const [step] = items.splice(index, 1)
    if (step !== undefined) {
      items.splice(index + by, 0, step)
      save(items)
    }
  }
  return (
    <>
      <Part title="Object motion">
        {steps.map((step, i) => (
          <div key={step.order}>
            <span>
              {step.order}. {choices.find((c) => c.value === step.id)?.says ?? 'Object'} ·{' '}
              {effects.find((e) => e.value === step.phase)?.says} · {step.startMs}–{step.startMs + step.durationMs} ms
            </span>
            {!look.canEdit ? null : (
              <div className="ao-row">
                <button
                  type="button"
                  className="ao-press"
                  aria-label={'Move build ' + step.order + ' earlier'}
                  disabled={i === 0}
                  onClick={() => shift(i, -1)}
                >
                  Earlier
                </button>
                <button
                  type="button"
                  className="ao-press"
                  aria-label={'Move build ' + step.order + ' later'}
                  disabled={i === steps.length - 1}
                  onClick={() => shift(i, 1)}
                >
                  Later
                </button>
                <button
                  type="button"
                  className="ao-press"
                  aria-label={'Remove build ' + step.order}
                  onClick={() => save(before.filter((_, j) => j !== i))}
                >
                  Remove
                </button>
              </div>
            )}
          </div>
        ))}
        {!look.canEdit ? null : (
          <>
            <Chosen says="Build object" value={selected} options={choices} onChoose={chooseObject} />
            <Chosen says="Build effect" value={phase} options={effects} onChoose={choosePhase} />
            <Entry kind="number" says="Duration in milliseconds" value={duration} onChange={setDuration} />
            <Entry kind="number" says="Delay in milliseconds" value={delay} onChange={setDelay} />
            {valid ? null : (
              <p role="alert">Enter 2 to 60,000 ms and a delay of 0 to 60,000 ms. Pulse needs an even duration.</p>
            )}
            <Press
              says="Add build"
              off={!valid || steps.length >= 256}
              look="plain"
              onPress={() => save([...before, { at: view.addressOf(selected), phase, durationMs, delayMs }])}
            />
          </>
        )}
      </Part>
      {look.canEdit ? (
        <PathPanel
          key={slide.id}
          view={view}
          slide={slide.id}
          choices={choices}
          triggers={shapes.filter(canTrigger).map((s) => s.id)}
          paths={paths}
        />
      ) : null}
    </>
  )
}
