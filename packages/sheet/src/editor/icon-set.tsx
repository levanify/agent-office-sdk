import type { ReactNode } from 'react'
import type { Instruction } from '@office/draw'
import { drawIcon, iconsNamed } from '../layout/icons.ts'

function Drawn({ instruction }: { readonly instruction: Instruction }): ReactNode {
  if (instruction.kind === 'group')
    return (
      <g transform={`matrix(${instruction.matrix.join(' ')})`}>
        {instruction.inside.map((one, i) => (
          <Drawn key={`${i + 1}`} instruction={one} />
        ))}
      </g>
    )
  if (instruction.kind !== 'path') return null
  const { path, fill, stroke } = instruction
  return (
    <path
      d={path}
      fill={fill?.kind === 'solid' ? fill.colour : 'none'}
      stroke={stroke?.colour}
      strokeWidth={stroke?.width}
    />
  )
}
export function IconSet({ name, reversed }: { readonly name: string; readonly reversed: boolean }): ReactNode {
  const icons = iconsNamed(name),
    shown = reversed ? icons.toReversed() : icons
  return (
    <span className="ao-icon-set" aria-hidden="true">
      {shown.map((icon, i) => (
        <svg key={`${i + 1}`} width="14" height="14" viewBox="0 0 14 14">
          {drawIcon(icon, { x: -0.5, y: -0.5, width: 16, height: 16 }, 'left').map((one, n) => (
            <Drawn key={`${n + 1}`} instruction={one} />
          ))}
        </svg>
      ))}
    </span>
  )
}
