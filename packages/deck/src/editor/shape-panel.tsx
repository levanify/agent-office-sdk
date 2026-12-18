import type { ReactNode } from 'react'
import { Amount, Chosen, Colours, IconPress, Part, Press, Tick, usePart, WritingBox, type Pick } from '@office/draw/editor'
import { restyle, reparagraph } from './command-edits.ts'
import { command, mayRun, run, type CommandName } from './commands.ts'
import type { ChosenShape } from './look.ts'
import { fontNames } from './font-names.data.ts'
import { useLength } from './lengths.ts'
import type { Open } from './panel-fields.tsx'
import { cropPicture, setPosition, setShapeStyle, type Placing } from './raw-edits.ts'
import type { ArrowEnd, Dash } from './shape-facts.ts'
import { inkFor, useTheme } from './theme-ink.ts'

const dashes: readonly Pick<Dash>[] = [{ value: 'solid', says: 'Solid' }, { value: 'dashed', says: 'Dashed' }, { value: 'dotted', says: 'Dotted' }, { value: 'dashDot', says: 'Dash and dot' }, { value: 'longDash', says: 'Long dashes' }]
const arrows: readonly Pick<ArrowEnd>[] = [{ value: 'none', says: 'None' }, { value: 'arrow', says: 'Arrow' }, { value: 'open', says: 'Open arrow' }, { value: 'stealth', says: 'Sharp arrow' }, { value: 'circle', says: 'Circle' }, { value: 'diamond', says: 'Diamond' }]
const orders = [{ name: 'front', says: 'To the front' }, { name: 'forward', says: 'Forward' }, { name: 'back', says: 'To the back' }, { name: 'backward', says: 'Backward' }] as const
export function Keys({ view, names }: Open & { readonly names: readonly CommandName[] }): ReactNode {
  const look = usePart(view.followers, 'state', () => view.look)
  return names.map((name) => { const { says, icon } = command(name), off = !mayRun(look, command(name)); return icon === undefined ? <Press key={name} says={says} look="plain" off={off} onPress={() => { run(view, name) }} /> : <IconPress key={name} says={says} icon={icon} off={off} onPress={() => { run(view, name) }} /> })
}
function Place({ view }: Open): ReactNode {
  const { shapes, canEdit } = usePart(view.followers, 'state', () => view.look), [first] = shapes, { sign, points } = useLength()
  if (first === undefined) return null
  const off = !canEdit || shapes.some((s) => s.still), noSize = off || shapes.some((s) => !s.sizes), noTurn = off || shapes.some((s) => !s.turns), same = (read: (s: ChosenShape) => number): number | undefined => (shapes.every((s) => Math.abs(read(s) - read(first)) < 0.005) ? read(first) : undefined)
  const long = (n: number | undefined): number | undefined => (n === undefined ? undefined : n / points), set = (to: Placing, says: string): void => { view.edit([setPosition(view.addresses, to)], says) }, across = same((s) => s.position.width), down = same((s) => s.position.height)
  return <Part title="Place and size">
    <div className="ao-pair"><Amount says="From the left" unit={sign} value={long(same((s) => s.position.x))} off={off} onDone={(n) => { set({ x: n * points }, 'Move') }} /><Amount says="From the top" unit={sign} value={long(same((s) => s.position.y))} off={off} onDone={(n) => { set({ y: n * points }, 'Move') }} /></div>
    <div className="ao-pair"><Amount says="Width" unit={sign} value={long(across)} off={noSize} least={0} onDone={(n) => { set({ width: n * points }, 'Resize') }} /><Amount says="Height" unit={sign} value={long(down)} off={noSize} least={0} onDone={(n) => { set({ height: n * points }, 'Resize') }} /></div>
    <div className="ao-pair"><Amount says="Turned" unit="°" value={same((s) => s.position.rotation)} off={noTurn} onDone={(n) => { set({ rotation: n }, 'Turn') }} /></div>
    <div className="ao-halves"><Press says="Flip across" look="plain" off={noTurn} onPress={() => { set({ flipH: !first.position.flipH }, 'Flip') }} /><Press says="Flip down" look="plain" off={noTurn} onPress={() => { set({ flipV: !first.position.flipV }, 'Flip') }} /></div>
    <div className="ao-row ao-tools" role="group" aria-label="Line up"><Keys view={view} names={['edgeLeft', 'edgeCentre', 'edgeRight', 'edgeTop', 'edgeMiddle', 'edgeBottom']} /></div>
    {shapes.length > 2 ? <div className="ao-row ao-tools"><Keys view={view} names={['spreadAcross', 'spreadDown']} /></div> : null}
    <div className="ao-halves">{orders.map(({ says, name }) => <Press key={name} says={says} look="plain" off={!canEdit} onPress={() => { run(view, name) }} />)}</div>
  </Part>
}
function Looks({ view }: Open): ReactNode {
  const facts = usePart(view.followers, 'state', () => view.facts.shape), { canEdit, shapes } = usePart(view.followers, 'state', () => view.look), theme = useTheme(view), swatches = theme.map((t) => t.colour)
  if (facts === undefined || !shapes.every((s) => ['text', 'shape', 'picture', 'line'].includes(s.kind))) return null
  const set = (look: Readonly<Record<string, unknown>>, says: string): void => { view.edit([setShapeStyle(view.addresses, look)], says) }, { fill, line, shadow } = facts, off = !canEdit, onlyLines = shapes.every((s) => s.kind === 'line'), now = line ?? { colour: theme.find((t) => t.name === 'dark1')?.colour ?? '#000000', width: 1, dash: 'solid', start: 'none', end: 'none' } as const
  return <Part title="Fill and line">
    {shapes.some((s) => s.kind === 'line') ? null : <div className="ao-row"><span>Fill{fill === 'other' ? ', a gradient or a picture' : ''}</span><Colours says="Fill colour" icon="fill" value={fill === 'other' ? undefined : fill} none="No fill" off={off} theme={swatches} onChoose={(colour) => { set({ fill: colour === null ? 'none' : inkFor(theme, colour) }, 'Fill colour') }} /></div>}
    <div className="ao-row"><span>Line{line === undefined ? ', none' : ''}</span><Colours says="Line colour" icon="borders" value={line?.colour} {...(onlyLines ? {} : { none: 'No line' })} off={off} theme={swatches} onChoose={(colour) => { set({ line: colour === null ? 'none' : { colour: inkFor(theme, colour), ...(line === undefined ? { width: 1 } : {}) } }, 'Line colour') }} /></div>
    {line === undefined ? null : <div className="ao-pair"><Amount says="Line width" unit="pt" value={now.width} least={0} most={1584} off={off} onDone={(width) => { set({ line: { width } }, 'Line width') }} /><Chosen says="Line style" value={now.dash} options={dashes} off={off} onChoose={(dash) => { set({ line: { dash } }, 'Line style') }} /></div>}
    {onlyLines ? <div className="ao-pair"><Chosen says="Begins with" value={now.start} options={arrows} off={off} onChoose={(start) => { set({ line: { start } }, 'Line end') }} /><Chosen says="Ends with" value={now.end} options={arrows} off={off} onChoose={(end) => { set({ line: { end } }, 'Line end') }} /></div> : null}
    <Tick says="Shadow" on={shadow} off={off} onTurn={(on) => { set({ shadow: on ? {} : 'none' }, 'Shadow') }} />
  </Part>
}
const anchors = [{ value: 'top', says: 'Top' }, { value: 'middle', says: 'Middle' }, { value: 'bottom', says: 'Bottom' }] as const
const fits = [{ value: 'none', says: 'Leave it as it is' }, { value: 'shrink', says: 'Make the text smaller' }, { value: 'grow', says: 'Make the box taller' }] as const
const spacings = [{ value: '0', says: 'Fixed' }, { value: '0.9', says: '0.9' }, { value: '1', says: 'Single' }, { value: '1.15', says: '1.15' }, { value: '1.5', says: '1.5' }, { value: '2', says: 'Double' }] as const
export function TextPart({ view }: Open): ReactNode {
  const { text, body, shapes, cells, canEdit } = usePart(view.followers, 'state', () => view.look), off = !canEdit, { sign, points } = useLength()
  if (text === undefined) return null
  const box = (textBox: Readonly<Record<string, unknown>>, says: string): void => { view.edit([setShapeStyle(view.addresses, { textBox })], says) }, boxed = body !== undefined && cells === undefined && shapes.every((s) => s.kind === 'shape' || s.kind === 'text'), spacing = spacings.find((s) => s.value === String(text.spacing)), options = spacing === undefined ? [{ value: 'own', says: String(text.spacing) }, ...spacings] : spacings
  return <Part title="Text">
    <div className="ao-pair"><Chosen says="Font" value={text.font} options={[...new Set([text.font, ...fontNames])].map((value) => ({ value, says: value }))} off={off} onChoose={(font) => { restyle(view, { font }, { font }, 'Change the font') }} /><Amount says="Font size" unit="pt" value={text.size} off={off} least={1} most={400} onDone={(size) => { restyle(view, { size }, { size }, 'Change the font size') }} /></div>
    <div className="ao-pair"><Chosen says="Between lines" value={spacing?.value ?? 'own'} options={options} off={off} onChoose={(value) => { if (value !== 'own' && value !== '0') reparagraph(view, { lineSpacing: Number(value) }, 'Line spacing') }} /><Amount says="Between letters" unit="pt" value={undefined} off={off} least={-100} most={100} onDone={(n) => { restyle(view, { spacing: n }, {}, 'Letter spacing') }} /></div>
    <div className="ao-pair"><Amount says="Space before" unit="pt" value={undefined} off={off} least={0} most={1584} onDone={(n) => { reparagraph(view, { spaceBefore: n }, 'Paragraph spacing') }} /><Amount says="Space after" unit="pt" value={undefined} off={off} least={0} most={1584} onDone={(n) => { reparagraph(view, { spaceAfter: n }, 'Paragraph spacing') }} /></div>
    <div className="ao-sides"><Press says="All capitals" look="plain" off={off} onPress={() => { restyle(view, { capitals: 'all' }, {}, 'All capitals') }} /><Press says="Small capitals" look="plain" off={off} onPress={() => { restyle(view, { capitals: 'small' }, {}, 'Small capitals') }} /><Press says="As typed" look="plain" off={off} onPress={() => { restyle(view, { capitals: 'none' }, {}, 'As typed') }} /></div>
    <div className="ao-sides"><Keys view={view} names={['above', 'below']} /><Press says="Right to left" look="plain" off={off} onPress={() => { reparagraph(view, { rightToLeft: true }, 'Right to left') }} /><Press says="Left to right" look="plain" off={off} onPress={() => { reparagraph(view, { rightToLeft: false }, 'Left to right') }} /></div>
    {boxed ? <>
      <div className="ao-pair"><Chosen says="Text stands at the" value={body.anchor} options={anchors} off={off} onChoose={(anchor) => { box({ anchor }, 'Place of the text') }} /><Chosen says="When it does not fit" value={body.fit} options={fits} off={off} onChoose={(fit) => { box({ fit }, 'How text fits') }} /></div>
      <Tick says="Wrap text at the side" on={body.wrap} off={off} onTurn={(wrap) => { box({ wrap }, 'Wrap text') }} />
      <div className="ao-fourths">{(['left', 'top', 'right', 'bottom'] as const).map((side) => <Amount key={side} says={`${side.slice(0, 1).toUpperCase()}${side.slice(1)}`} unit={sign} value={body.insets[side] / points} least={0} most={35} off={off} onDone={(n) => { box({ inset: { [side]: n * points } }, 'Room around the text') }} />)}</div>
    </> : null}
  </Part>
}
function PicturePart({ view }: Open): ReactNode {
  const crop = usePart(view.followers, 'state', () => view.facts.shape?.crop), { shapes, canEdit } = usePart(view.followers, 'state', () => view.look), cropping = usePart(view.followers, 'state', () => view.state.doing.kind === 'cropping'), [only] = shapes
  if (crop === undefined || shapes.length !== 1 || only === undefined) return null
  const cropped = crop.left !== 0 || crop.top !== 0 || crop.right !== 0 || crop.bottom !== 0, shares = (side: keyof typeof crop, n: number): void => { view.edit([cropPicture(view.addressOf(only.id), { ...crop, [side]: n / 100 })], 'Crop') }
  return <Part title="Picture">
    <div className="ao-sides"><Press says={cropping ? 'Done' : 'Crop'} look={cropping ? 'main' : 'plain'} off={!canEdit} onPress={() => { if (cropping) { view.send({ kind: 'stop' }); view.takeKeys() } else { run(view, 'crop'); view.takeKeys() } }} /><Press says="Show all of it" look="plain" off={!canEdit || !cropped} onPress={() => { view.edit([cropPicture(view.addressOf(only.id), { left: 0, top: 0, right: 0, bottom: 0 })], 'Show all of a picture') }} /><Press says="Replace" look="plain" off={!canEdit} onPress={() => { view.openDialog('picture') }} /></div>
    <div className="ao-fourths">{(['left', 'top', 'right', 'bottom'] as const).map((side) => <Amount key={side} says={`Off the ${side}`} unit="%" value={crop[side] * 100} least={-400} most={99} off={!canEdit} onDone={(n) => { shares(side, n) }} />)}</div>
  </Part>
}
function About({ view }: Open): ReactNode {
  const description = usePart(view.followers, 'state', () => view.facts.shape?.description), { shapes, canEdit } = usePart(view.followers, 'state', () => view.look), [only] = shapes
  if (description === undefined || shapes.length !== 1 || only === undefined) return null
  return <Part title="What it shows"><WritingBox key={`${only.id} ${description}`} says="Say it for people who cannot see it" button="Save" initialText={description} off={!canEdit} onSave={(text) => view.edit([setShapeStyle(view.addresses, { description: text })], 'Describe a shape')} /></Part>
}
export function ShapePanel({ view }: Open): ReactNode { return <><PicturePart view={view} /><Place view={view} /><Looks view={view} /><TextPart view={view} /><About view={view} /></> }
