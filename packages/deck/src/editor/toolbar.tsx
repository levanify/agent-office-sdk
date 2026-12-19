import type { MouseEvent, ReactNode } from 'react'
import { BarGap, Choice, Colours, IconPress, Menu, Press, isApple, usePart, usePartOfFile, type MenuItem } from '@office/draw/editor'
import { restyle } from './command-edits.ts'
import { command, mayRun, run, type CommandName } from './commands.ts'
import type { DeckView } from './deck-view.ts'
import { fontNames, fontSizes, linesToAdd, shapesToAdd } from './font-names.data.ts'
import { itemsOf } from './menu-choices.ts'
import { setShapeStyle } from './raw-edits.ts'
import { shownKeys } from './slide-keys.ts'
import { inkFor, useTheme } from './theme-ink.ts'

interface Open { readonly view: DeckView }
function Do({ view, name }: Open & { readonly name: CommandName }): ReactNode {
  const look = usePart(view.followers, 'state', () => view.look), known = command(name), { says, icon, on } = known, keys = shownKeys(name, isApple())
  return <IconPress says={keys === undefined ? says : `${says} (${keys})`} icon={icon ?? 'more'} {...(on === undefined ? {} : { on: on(look) })} off={!mayRun(look, known)} onPress={() => { run(view, name) }} />
}
function History({ view }: Open): ReactNode {
  const canUndo = usePartOfFile(view.host, (v) => v.canUndo), canRedo = usePartOfFile(view.host, (v) => v.canRedo), apple = isApple()
  return <><IconPress says={`Undo (${shownKeys('undo', apple) ?? ''})`} icon="undo" off={!canUndo} onPress={() => { run(view, 'undo') }} /><IconPress says={`Redo (${shownKeys('redo', apple) ?? ''})`} icon="redo" off={!canRedo} onPress={() => { run(view, 'redo') }} /></>
}
function Adding({ view }: Open): ReactNode {
  const off = !usePart(view.followers, 'state', () => view.canEdit), layouts = usePart(view.followers, 'state', () => view.facts.layouts), none = usePart(view.followers, 'state', () => view.look.slides === 0)
  const place = (what: string) => (): void => { view.send({ kind: 'place', what }); view.takeKeys() }
  return <>
    <Press says="New slide" icon="plus" off={off} onPress={() => { run(view, 'newSlide') }} /><Menu says="New slide with another layout" icon="down" off={off} items={layouts.map((name) => ({ says: name, onPress: () => { view.addSlide(name) } }))} />
    <BarGap /><Do view={view} name="textBox" /><Do view={view} name="picture" />
    <Menu says="Shape" icon="shape" off={off || none} items={shapesToAdd.map(({ kind, says }) => ({ says, onPress: place(kind) }))} /><Menu says="Line" icon="line" off={off || none} items={linesToAdd.map(({ kind, says }) => ({ says, onPress: place(kind) }))} />
    <Do view={view} name="table" /><Do view={view} name="chart" />
  </>
}
function Looks({ view }: Open): ReactNode {
  const look = usePart(view.followers, 'state', () => view.look), fill = usePart(view.followers, 'state', () => view.facts.shape?.fill), line = usePart(view.followers, 'state', () => view.facts.shape?.line), theme = useTheme(view), swatches = theme.map((t) => t.colour), { text, shapes, canEdit, cells } = look
  const off = !canEdit || text === undefined, font = text?.font ?? '', size = text?.size ?? 0, names = [...new Set([...(font === '' ? [] : [font]), ...fontNames])], sizes = [...new Set<number>([...(size === 0 ? [] : [Math.round(size * 10) / 10]), ...fontSizes])].sort((a, b) => a - b), noFill = !canEdit || cells !== undefined || shapes.length === 0 || !shapes.every((s) => ['text', 'shape', 'picture'].includes(s.kind)), noLine = !canEdit || cells !== undefined || shapes.length === 0 || !shapes.every((s) => ['text', 'shape', 'picture', 'line'].includes(s.kind))
  return <>
    <span className="ao-bar-part" data-until="4"><Choice says="Font" value={font} options={[...(font === '' ? [{ value: '', says: 'Font' }] : []), ...names.map((n) => ({ value: n, says: n }))]} off={off} width={112} onChoose={(name) => { restyle(view, { font: name }, { font: name }, 'Change the font') }} />
    <Choice says="Font size" value={size === 0 ? '' : String(Math.round(size * 10) / 10)} options={[...(size === 0 ? [{ value: '', says: '' }] : []), ...sizes.map((n) => ({ value: String(n), says: String(n) }))]} off={off} width={56} onChoose={(n) => { restyle(view, { size: Number(n) }, { size: Number(n) }, 'Change the font size') }} /></span>
    <Do view={view} name="bold" /><Do view={view} name="italic" /><Do view={view} name="underline" />
    <Colours says="Text colour" icon="textColour" value={text?.colour} off={off} theme={swatches} onChoose={(colour) => { if (colour !== null) restyle(view, { colour: inkFor(theme, colour) }, { colour }, 'Text colour') }} />
    <span className="ao-bar-part" data-until="2"><BarGap /><Menu says="Align text" icon={text?.align === 'center' ? 'alignCentre' : text?.align === 'right' ? 'alignRight' : text?.align === 'justify' ? 'justify' : 'alignLeft'} off={off} items={itemsOf(view, look, ['left', 'centre', 'right', 'justify', 'line', 'indent', 'outdent'])} /><Do view={view} name="bullets" /><Do view={view} name="numbers" /></span>
    <span className="ao-bar-part" data-until="3"><BarGap /><Colours says="Fill colour" icon="fill" value={fill === 'other' ? undefined : fill} none="No fill" off={noFill} theme={swatches} onChoose={(colour) => { view.edit([setShapeStyle(view.addresses, { fill: colour === null ? 'none' : inkFor(theme, colour) })], 'Fill colour') }} />
    <Colours says="Line colour" icon="borders" value={line?.colour} none="No line" off={noLine} theme={swatches} onChoose={(colour) => { view.edit([setShapeStyle(view.addresses, { line: colour === null ? 'none' : { colour: inkFor(theme, colour), ...(line === undefined ? { width: 1 } : {}) } })], 'Line colour') }} /></span>
  </>
}
const moved = [{ until: 2, names: ['left', 'centre', 'right', 'justify', 'bullets', 'numbers', 'indent', 'outdent'] }] as const
export function Toolbar({ view, onPresent }: Open & { readonly onPresent: () => void }): ReactNode {
  const look = usePart(view.followers, 'state', () => view.look), slides = usePart(view.followers, 'state', () => view.look.slides)
  const keep = (event: MouseEvent): void => { if (!(event.target instanceof HTMLSelectElement) && !(event.target instanceof HTMLInputElement)) event.preventDefault() }
  const arrange: readonly MenuItem[] = itemsOf(view, look, ['front', 'forward', 'backward', 'back', 'line', 'group', 'ungroup', 'line', 'edgeLeft', 'edgeCentre', 'edgeRight', 'edgeTop', 'edgeMiddle', 'edgeBottom', 'line', 'spreadAcross', 'spreadDown', 'line', 'duplicate', 'delete'])
  return <div data-round="bar" className="ao-bar ao-deck-bar" role="toolbar" aria-label="Editing" onMouseDown={keep}>
    <History view={view} /><BarGap /><Adding view={view} /><BarGap /><Looks view={view} /><BarGap />
    <span className="ao-bar-part ao-deck-menus"><Menu says="Arrange" shown="Arrange" items={arrange} />
    <Menu says="Links, sources and checks" shown="Review" items={itemsOf(view, look, ['webLink', 'fileLink', 'source', 'comment', 'line', 'links', 'sources', 'checks'])} /></span>
    <BarGap /><Do view={view} name="find" /><Do view={view} name="format" />
    <span className="ao-bar-end"><span className="ao-bar-more"><Menu says="More" icon="more" items={moved.flatMap(({ until, names }) => itemsOf(view, look, names).map((item) => ({ ...item, until })))} /></span>
    {look.canEdit ? <IconPress says="Presenter view" icon="deck" off={slides === 0} onPress={onPresent} /> : null}
    <Press says="Present" icon="play" look="plain" off={slides === 0} onPress={() => { run(view, 'present') }} /></span>
  </div>
}
