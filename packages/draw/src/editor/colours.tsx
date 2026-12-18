import type { ReactNode } from 'react'
import { Over } from './menu.tsx'
import type { IconName } from './icon.tsx'

const ready = ['#000000', '#3f4552', '#6b7280', '#9aa1ad', '#c5cad3', '#e3e5ea', '#f3f4f7', '#ffffff', '#8b5e34', '#d6b88f', '#b42318', '#e0533d', '#f08c2e', '#f5c03b', '#7fae3a', '#11734a', '#1b8a8f', '#1f5eff', '#5b3fd6', '#b0379a', '#fdecea', '#fde3d8', '#fdf0dd', '#fdf7d9', '#eef6df', '#e3f4ec', '#dff3f3', '#e6edff', '#ece8fc', '#fae6f5'] as const
interface Coloured { readonly says: string; readonly icon: IconName; readonly value: string | undefined; readonly none?: string; readonly off?: boolean; readonly theme?: readonly string[]; readonly onChoose: (colour: string | null) => void }
const key = (colour: string, i: number): string => `${i} ${colour}`
export function Colours({ says, icon, value, none, off, theme, onChoose }: Coloured): ReactNode {
  const chip = (colour: string, i: number): ReactNode => <button key={key(colour, i)} type="button" className="ao-colour" style={{ background: colour }} title={colour} aria-label={colour} aria-pressed={value === colour} onClick={() => { onChoose(colour) }} />
  return <Over says={says} icon={icon} off={off}>
    {theme === undefined || theme.length === 0 ? null : <div className="ao-colours">{theme.map(chip)}</div>}
    <div className="ao-colours">{ready.map(chip)}</div>
    <div className="ao-line" />
    <label className="ao-item">Another colour<input type="color" value={value ?? '#000000'} onChange={(event) => { onChoose(event.currentTarget.value) }} /></label>
    {none === undefined ? null : <button type="button" className="ao-item" onClick={() => { onChoose(null) }}>{none}</button>}
  </Over>
}
