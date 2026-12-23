import { useId, type ReactNode } from 'react'
import { Amount, Colours, Part, Tick, usePart } from '@office/draw/editor'
import type { PictureEffects } from '../model/picture-effects.ts'
import type { Open } from './panel-fields.tsx'
import { setShapeStyle } from './raw-edits.ts'
import { useTheme } from './theme-ink.ts'

const filters = [
  { value: 'none', says: 'Original colours' },
  { value: 'grayscale', says: 'Grayscale' },
  { value: 'blackWhite', says: 'Black and white' },
  { value: 'sepia', says: 'Sepia' },
] as const

export function PictureEffectsPanel({ view }: Open): ReactNode {
  const effects = usePart(view.followers, 'state', () => view.facts.shape?.treatments)
  const off = usePart(view.followers, 'state', () => !view.canEdit)
  const theme = useTheme(view),
    filterId = useId()
  if (effects === undefined) return null
  const { glow, reflection, filter } = effects
  const set = (look: PictureEffects): void => {
    view.edit([setShapeStyle(view.addresses, look)], 'Picture effects')
  }
  const halo = (radius: number, colour: string, opacity: number): void => {
    set({ glow: { radius, colour: { fixed: colour, opacity } } })
  }
  return (
    <Part title="Picture effects">
      <div className="ao-field">
        <label htmlFor={filterId}>Picture filter</label>
        <select
          id={filterId}
          className="ao-choice ao-boxed"
          value={filter ?? 'none'}
          disabled={off}
          onChange={(event) => {
            const choice = filters.find((option) => option.value === event.currentTarget.value)
            if (choice !== undefined) set({ filter: choice.value })
          }}
        >
          {filters.map((option) => (
            <option key={option.value} value={option.value}>
              {option.says}
            </option>
          ))}
        </select>
      </div>
      <Tick
        says="Glow"
        on={glow !== undefined}
        off={off}
        onTurn={(on) => {
          set({ glow: on ? { radius: 6, colour: { theme: 'accent1', opacity: 0.65 } } : 'none' })
        }}
      />
      {glow === undefined ? null : (
        <>
          <div className="ao-row">
            <span>Glow colour</span>
            <Colours
              says="Glow colour"
              icon="fill"
              value={glow.colour}
              theme={theme.map((t) => t.colour)}
              off={off}
              onChoose={(colour) => {
                if (colour !== null) halo(glow.radius, colour, glow.opacity)
              }}
            />
          </div>
          <div className="ao-pair">
            <Amount
              says="Glow radius"
              unit="pt"
              value={glow.radius}
              least={1}
              most={100}
              off={off}
              onDone={(radius) => {
                halo(radius, glow.colour, glow.opacity)
              }}
            />
            <Amount
              says="Glow opacity"
              unit="%"
              value={glow.opacity * 100}
              least={0}
              most={100}
              off={off}
              onDone={(value) => {
                halo(glow.radius, glow.colour, value / 100)
              }}
            />
          </div>
        </>
      )}
      <Tick
        says="Reflection"
        on={reflection !== undefined}
        off={off}
        onTurn={(on) => {
          set({ reflection: on ? { length: 0.5, opacity: 0.45, distance: 4 } : 'none' })
        }}
      />
      {reflection === undefined ? null : (
        <>
          <Amount
            says="Reflection distance"
            unit="pt"
            value={reflection.distance}
            least={0}
            most={100}
            off={off}
            onDone={(distance) => {
              set({ reflection: { ...reflection, distance } })
            }}
          />
          <div className="ao-pair">
            <Amount
              says="Reflection length"
              unit="%"
              value={reflection.length * 100}
              least={1}
              most={100}
              off={off}
              onDone={(value) => {
                set({ reflection: { ...reflection, length: value / 100 } })
              }}
            />
            <Amount
              says="Reflection opacity"
              unit="%"
              value={reflection.opacity * 100}
              least={0}
              most={100}
              off={off}
              onDone={(value) => {
                set({ reflection: { ...reflection, opacity: value / 100 } })
              }}
            />
          </div>
        </>
      )}
    </Part>
  )
}
