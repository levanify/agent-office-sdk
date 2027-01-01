import { Result } from 'effect'
import { readAs } from '@office/core'
import { useState, type ReactNode } from 'react'
import { Chosen, Entry, Part, Press } from '@office/draw/editor'
import { PathInput, type MotionPath, type Point } from '../model/motion-path.ts'
import type { DeckView } from './deck-view.ts'
import { setBuilds } from './raw-edits.ts'

interface RouteEditor {
  readonly view: DeckView
  readonly slide: string
  readonly choices: readonly { readonly value: string; readonly says: string }[]
  readonly paths: readonly MotionPath[]
  readonly triggers: readonly string[]
}
const percent = (value: number) => String(Number((value * 100).toFixed(8)))
export function PathPanel(props: RouteEditor): ReactNode {
  const { choices, paths, triggers, view, slide } = props
  const [selected, choose] = useState('')
  const id = choices.some((s) => s.value === selected) ? selected : choices[0]?.value
  if (id === undefined || triggers.length === 0) return null
  const active = paths.find((p) => p.id === id)
  const name = (id: string) => choices.find((s) => s.value === id)?.says ?? id
  const others = (omit: string) =>
    paths
      .filter((p) => p.id !== omit)
      .map((p) => ({
        at: slide + '/' + p.id,
        trigger: slide + '/' + p.trigger,
        durationMs: p.durationMs,
        points: [...p.points],
      }))
  const replace = (paths: readonly PathInput[]) => view.edit([setBuilds(slide, { paths })], 'Change click paths')
  return (
    <Part title="Click paths">
      {paths.map((path) => (
        <div key={path.id}>
          <p>
            {name(path.trigger)} moves {name(path.id)} in {path.durationMs} ms
          </p>
          <Press
            says={'Remove path for ' + name(path.id)}
            look="plain"
            onPress={() => {
              replace(others(path.id))
            }}
          />
        </div>
      ))}
      <Chosen says="Moving object" value={id} options={choices} onChoose={choose} />
      <RouteFields
        key={JSON.stringify([slide, id, active])}
        initialPath={active}
        source={slide + '/' + id}
        triggers={choices.filter((c) => triggers.includes(c.value))}
        save={(p) => {
          replace([...others(id), p])
        }}
      />
    </Part>
  )
}
interface Fields {
  readonly initialPath: MotionPath | undefined
  readonly source: string
  readonly triggers: RouteEditor['choices']
  readonly save: (p: PathInput) => void
}
function RouteFields({ initialPath, source, triggers, save }: Fields): ReactNode {
  const last = initialPath?.points.at(-1)
  const [trigger, choose] = useState(initialPath?.trigger ?? triggers[0]?.value ?? '')
  const [bends, update] = useState<readonly Point[]>(initialPath?.points.slice(0, -1) ?? [])
  const [x, left] = useState(percent(last?.x ?? 0.25)),
    [y, down] = useState(percent(last?.y ?? 0))
  const [duration, setDuration] = useState(String(initialPath?.durationMs ?? 1000))
  const end = { x: Number(x) / 100, y: Number(y) / 100 }
  const valid = x.trim() !== '' && y.trim() !== '' && Math.abs(end.x) <= 1 && Math.abs(end.y) <= 1
  const resolved = readAs(PathInput, { at: source, trigger, points: [...bends, end], durationMs: Number(duration) })
  const ready =
    valid &&
    Result.isSuccess(resolved) &&
    resolved.success.points.some((p) => p.x !== 0 || p.y !== 0) &&
    triggers.some((t) => t.value === trigger)
  return (
    <>
      <Chosen says="Click trigger" options={triggers} value={trigger} onChoose={choose} />
      <p>
        Enter offsets from the original position as percentages of slide width and height. Positive values move right
        and down.
      </p>
      {bends.map((bend, i) => (
        <div className="ao-row" key={i}>
          <span>
            {percent(bend.x)}%, {percent(bend.y)}%
          </span>
          <Press
            says={'Remove point ' + (i + 1)}
            look="plain"
            onPress={() => update(bends.filter((_, j) => i !== j))}
          />
        </div>
      ))}
      <Entry says="Horizontal percent" value={x} kind="number" onChange={left} />
      <Entry says="Vertical percent" value={y} kind="number" onChange={down} />
      <Press
        says="Add intermediate point"
        look="plain"
        off={!valid || bends.length >= 63}
        onPress={() => update([...bends, end])}
      />
      <Entry says="Path duration in milliseconds" value={duration} kind="number" onChange={setDuration} />
      {!ready ? <p>Move at least once. Enter percentages from −100 to 100 and a duration of 2 to 60,000 ms.</p> : null}
      <Press
        says="Save click path"
        look="plain"
        off={!ready}
        onPress={() => {
          if (ready) save(resolved.success)
        }}
      />
    </>
  )
}
