import { Icon, Press } from '@office/draw/editor'
import { useId, useState, type ReactNode } from 'react'

const sides = Object.freeze(['left', 'top', 'right', 'bottom'] as const)
type Cut = Readonly<Record<(typeof sides)[number], number>>
const whole: Cut = Object.freeze({ left: 0, top: 0, right: 0, bottom: 0 })

export function CropChoice({ crop }: { readonly crop: (kept: Cut) => void }): ReactNode {
  const id = useId()
  const [cut, set] = useState(whole)
  const isPossible = cut.left + cut.right < 95 && cut.top + cut.bottom < 95 && cut !== whole
  return (
    <>
      <button type="button" className="ao-press" title="Crop picture" aria-label="Crop picture" popoverTarget={id}>
        <Icon name="crop" />
        <Icon name="down" />
      </button>
      <div id={id} popover="auto" className="ao-over pdf-crop">
        <p>Cut off from each side</p>
        {sides.map((side) => (
          <label key={side}>
            {side}
            <input
              type="range"
              min={0}
              max={90}
              value={cut[side]}
              aria-label={`Cut from the ${side}`}
              onChange={(event) => set({ ...cut, [side]: Number(event.currentTarget.value) })}
            />
            <span>{cut[side]}%</span>
          </label>
        ))}
        <div className="pdf-crop-preview">
          <span style={{ inset: `${cut.top}% ${cut.right}% ${cut.bottom}% ${cut.left}%` }} />
        </div>
        <Press
          says="Crop"
          look="main"
          off={!isPossible}
          onPress={() => {
            crop({
              left: cut.left / 100,
              top: cut.top / 100,
              right: 1 - cut.right / 100,
              bottom: 1 - cut.bottom / 100,
            })
            set(whole)
          }}
        />
      </div>
    </>
  )
}
