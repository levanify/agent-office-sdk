import { useState, type ReactNode } from 'react'
import { Colours, Press, usePart, useRead } from '@office/draw/editor'
import { Amount, Chosen, Entry, Part, Tick, Written, type Open } from './panel-fields.tsx'
import { fontNames } from './names.data.ts'
import { setNamedStyle, setParagraphStyle } from './raw-edits.ts'
import { styleEdits } from './style-edits.ts'
import { styleLook, characterStyles } from './style-look.ts'
import { inkFor } from './style-names.ts'

export function StylesPanel({ view }: Open): ReactNode {
  const facts = usePart(view.followers, 'state', () => view.styles), { paragraph, text, canEdit, chosen } = usePart(view.followers, 'state', () => view.lookShown), now = paragraph.style ?? facts.names[0] ?? 'Normal', [name, setName] = useState(''), look = useRead(view.host, ({ reader }) => styleLook(reader, now)), words = useRead(view.host, ({ reader }) => characterStyles(reader)), off = !canEdit || look === undefined
  const change = (how: Readonly<Record<string, unknown>>): void => { view.edit([setNamedStyle(now, how)], `Change the style ${now}`) }, sample = { text: { font: text.font, size: text.size, bold: text.bold, italic: text.italic, colour: text.colour }, style: { align: paragraph.align, spaceBefore: paragraph.before, spaceAfter: paragraph.after, lineSpacing: paragraph.line } }
  const make = (): void => { const wanted = name.trim(); if (view.edit([setNamedStyle(wanted, { basedOn: facts.own.includes(now) ? now : null, ...sample }), setParagraphStyle(view.chosenParagraphs, { named: wanted })], `Make the style ${wanted}`)) setName('') }
  return <>
    <Part title="Styles of this document"><div className="ao-list" role="listbox" aria-label="Styles">{facts.names.map((n) => <button key={n} type="button" role="option" className="ao-jump" aria-selected={n === now} disabled={!canEdit} onClick={() => { view.edit([setParagraphStyle(view.chosenParagraphs, { named: n })], `Style ${n}`) }}><b>{n}</b>{facts.own.includes(n) ? null : <em>Not used yet</em>}</button>)}</div>
      {canEdit ? <div className="ao-sides"><Press says="Use only the style" look="plain" onPress={() => { view.edit([setParagraphStyle(view.chosenParagraphs, { clear: true })], 'Use only the style') }} /></div> : null}</Part>
    {words.length === 0 || !canEdit ? null : <Part title="Styles for chosen words"><div className="ao-sides">{words.map((w) => <Press key={w} says={w} look="plain" off={!chosen} onPress={() => { view.edit(styleEdits(view, undefined, w), `Style ${w}`) }} />)}</div></Part>}
    {look === undefined ? null : <Part title={`Change "${now}" everywhere`}>
      <Written says="Font" value={look.font} suggestions={fontNames} off={off} onDone={(font) => { if (font.trim() !== '') change({ text: { font: font.trim() } }) }} />
      <div className="ao-pair"><Amount says="Size" value={look.size} unit="pt" off={off} least={1} most={400} onDone={(size) => { change({ text: { size } }) }} /><div className="ao-row"><span>Colour</span><Colours says="Colour of this style" icon="textColour" value={look.colour} none="As the document says" off={off} theme={facts.swatches} onChoose={(colour) => { change({ text: { colour: colour === null ? null : inkFor(facts, colour) } }) }} /></div></div>
      <div className="ao-pair"><Tick says="Bold" on={look.bold} off={off} onTurn={(bold) => { change({ text: { bold } }) }} /><Tick says="Italic" on={look.italic} off={off} onTurn={(italic) => { change({ text: { italic } }) }} /></div>
      <div className="ao-pair"><Amount says="Space before" value={look.before} unit="pt" off={off} least={0} most={600} onDone={(spaceBefore) => { change({ style: { spaceBefore } }) }} /><Amount says="Space after" value={look.after} unit="pt" off={off} least={0} most={600} onDone={(spaceAfter) => { change({ style: { spaceAfter } }) }} /></div>
      {look.level === undefined ? null : <Chosen says="Numbers of the headings" value={look.numbered ? 'on' : 'off'} off={off} options={[{ value: 'off', says: 'None' }, { value: 'on', says: '1, 1.1, 1.1.1' }]} onChoose={(how) => { change({ style: how === 'on' ? { bullet: { numbers: '1.1.1' }, level: look.level } : { bullet: 'none' } }) }} />}
      <div className="ao-sides"><Press says="Make it look like the text here" look="plain" off={off} onPress={() => { change(sample) }} /></div></Part>}
    {canEdit ? <Part title="A new style from the text here"><Entry says="Name" value={name} onChange={setName} /><div className="ao-sides"><Press says="Make the style" look="plain" off={name.trim() === '' || facts.names.some((n) => n.toLowerCase() === name.trim().toLowerCase())} onPress={make} /></div></Part> : null}
  </>
}
