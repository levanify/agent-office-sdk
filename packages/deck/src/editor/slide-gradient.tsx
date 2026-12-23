import { useState, type ReactNode } from 'react'
import { Entry, Press, usePart } from '@office/draw/editor'
import type { Background } from '../model/slide-background.ts'
import type { Open } from './panel-fields.tsx'
import { setBackground } from './raw-edits.ts'

function Gradient({ view, fill }: Open & Pick<Background, 'fill'>): ReactNode {
  const gradient = fill.kind === 'gradient' ? fill : undefined
  const [from, setFrom] = useState(gradient?.stops[0]?.colour ?? (fill.kind === 'solid' ? fill.ink.colour : '#173B54'))
  const [to, setTo] = useState(gradient?.stops.at(-1)?.colour ?? (from === '#FFFFFF' ? '#173B54' : '#FFFFFF'))
  const [degrees, setDegrees] = useState(String(gradient?.angle ?? 90))
  const angle = Number(degrees)
  const valid =
    /^#[0-9a-f]{6}$/i.test(from) && /^#[0-9a-f]{6}$/i.test(to) && degrees.trim() !== '' && angle >= 0 && angle <= 360
  return (
    <>
      <div className="ao-pair">
        <Entry says="Gradient start" value={from} onChange={setFrom} />
        <Entry says="Gradient end" value={to} onChange={setTo} />
      </div>
      <Entry kind="number" says="Gradient angle" value={degrees} onChange={setDegrees} />
      {valid ? (
        <div
          aria-label="Gradient preview"
          role="img"
          style={{ height: 16, background: 'linear-gradient(' + (angle + 90) + 'deg,' + from + ',' + to + ')' }}
        />
      ) : (
        <p>Enter two #RRGGBB colours and an angle from 0 to 360 degrees.</p>
      )}
      <Press
        says="Apply gradient"
        look="plain"
        off={!valid}
        onPress={() => {
          view.edit([setBackground(view.choice.slides, { from, to, angle })], 'Gradient background')
        }}
      />
    </>
  )
}

export function SlideGradient({ view, source, fill }: Open & Background): ReactNode {
  const allowed = usePart(view.followers, 'state', () => view.canEdit && view.can('setBackground'))
  const slide = usePart(view.followers, 'state', () => view.choice.slide)
  const label = fill.kind === 'solid' ? fill.ink.colour : fill.kind
  return (
    <>
      <span role="status" aria-label="Current background">
        {label} · {source}
      </span>
      {allowed ? (
        <>
          <Gradient key={slide + JSON.stringify(fill)} view={view} fill={fill} />
          <Press
            says="Use inherited background"
            look="plain"
            onPress={() => {
              view.edit([setBackground(view.choice.slides, null)], 'Use inherited background')
            }}
          />
        </>
      ) : null}
    </>
  )
}
