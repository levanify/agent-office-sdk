import type { ReactNode } from 'react'
import { Colours, Entry, Tick, usePartOfFile, useRead } from '@office/draw/editor'
import type { FormatDraft, RuleLook } from './format-draft.ts'
import type { Open } from './panel-fields.tsx'
import { lookPresets } from './rule-choices.data.ts'
import { inkSaid, inkShown, lookStyle } from './rule-ink.ts'

type Field = keyof RuleLook
function changed(look: RuleLook, field: Field, to: RuleLook): RuleLook { const { [field]: _gone, ...rest } = look; return { ...rest, ...to } }
export function LookPart({ view, draft, onChange }: Open & { readonly draft: FormatDraft; readonly onChange: (look: RuleLook) => void }): ReactNode {
  const { look } = draft, theme = usePartOfFile(view.host, (file) => file.reader.theme.colours), { sample, colour, fill, presets } = useRead(view.host, () => ({ sample: lookStyle(view, look), colour: inkShown(view, look.colour), fill: inkShown(view, look.fill), presets: lookPresets.map((p) => ({ ...p, style: lookStyle(view, p.look) })) }))
  const ink = (hex: string | null, field: 'colour' | 'fill'): void => { onChange(changed(look, field, hex === null ? {} : { [field]: inkSaid(view.book, hex) })) }
  return <>
    <div className="ao-look-row"><p className="ao-look-sample" style={sample}>AaBb 1,234</p><Colours says="Fill colour" icon="fill" value={fill} none="No fill" theme={theme} onChoose={(hex) => { ink(hex, 'fill') }} /><Colours says="Text colour" icon="textColour" value={colour} none="As the cell" theme={theme} onChoose={(hex) => { ink(hex, 'colour') }} /></div>
    <div className="ao-look-presets">{presets.map((p) => <button key={p.says} type="button" className="ao-look-preset" style={p.style} onClick={() => { onChange(p.look) }}>{p.says}</button>)}</div>
    <div className="ao-look-ticks"><Tick says="Bold" on={look.bold === true} onTurn={(on) => { onChange(changed(look, 'bold', on ? { bold: true } : {})) }} /><Tick says="Italic" on={look.italic === true} onTurn={(on) => { onChange(changed(look, 'italic', on ? { italic: true } : {})) }} /><Tick says="Underline" on={look.underline === 'single' || look.underline === 'double'} onTurn={(on) => { onChange(changed(look, 'underline', on ? { underline: 'single' } : {})) }} /><Tick says="Strike through" on={look.strike === true} onTurn={(on) => { onChange(changed(look, 'strike', on ? { strike: true } : {})) }} /><Tick says="Line around" on={look.border !== undefined && look.border !== null && look.border !== 'none'} onTurn={(on) => { onChange(changed(look, 'border', on ? { border: 'thin' } : {})) }} /></div>
    <Entry says="Number format" value={look.numberFormat ?? ''} hint="As the cell" onChange={(code) => { onChange(changed(look, 'numberFormat', code === '' ? {} : { numberFormat: code })) }} />
    {draft.lookWhole || draft.lookTouched ? null : <p className="ao-quiet">This rule has more in its look than we can show here. It stays while you leave the look alone</p>}
  </>
}
