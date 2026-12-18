import type { ReactNode } from 'react'
import { Icon, IconPress, Menu, Press, usePart, usePartOfFile } from '@office/draw/editor'
import type { DeckView } from './deck-view.ts'
import { run } from './commands.ts'

interface Open { readonly view: DeckView }
const many = (count: number, one: string, more: string): string => `${new Intl.NumberFormat('en').format(count)} ${count === 1 ? one : more}`
const doing = { placing: 'Draw on the slide, or click. Esc to stop', cropping: 'Drag the black corners. Enter when it is right', dragging: undefined, looking: undefined, writing: undefined } as const
function Mode({ view }: Open): ReactNode {
  const notice = usePart(view.followers, 'state', () => view.notice), kind = usePart(view.followers, 'state', () => view.state.doing.kind), connected = usePartOfFile(view.host, (v) => v.connected), sending = usePartOfFile(view.host, (v) => v.waiting), unfinished = usePartOfFile(view.host, (v) => v.unfinished), unsaved = sending + unfinished, words = doing[kind]
  if (notice !== undefined) return <span className="ao-status-word ao-notice" role="status">{notice}</span>
  if (!connected) return <span className="ao-status-word" data-kind="warn"><Icon name="warning" />Offline. {unsaved === 0 ? 'Nothing is waiting to be saved' : `${many(unsaved, 'change is', 'changes are')} waiting to be saved`}</span>
  if (words !== undefined) return <span className="ao-status-word" role="status">{words}</span>
  return <span className="ao-status-word">{sending > 0 ? 'Saving' : unfinished > 0 ? 'Not saved yet' : 'Ready'}</span>
}
const steps = [0.25, 0.5, 0.75, 1, 1.5, 2, 3, 4] as const
export function StatusLine({ view }: Open): ReactNode {
  const zoom = usePart(view.followers, 'frame', () => Math.round(view.zoom * 100)), fits = usePart(view.followers, 'state', () => view.fits), { number, slides, chosenSlides } = usePart(view.followers, 'state', () => view.look), old = usePart(view.followers, 'state', () => view.links.all.filter((l) => l.state === 'changed').length), notes = usePart(view.followers, 'state', () => view.notesShown)
  return <div data-round="bar" className="ao-status" onMouseDown={(event) => { event.preventDefault() }}><Mode view={view} />
    {old > 0 ? <button type="button" className="ao-status-word" data-kind="warn" onClick={() => { if (view.panel !== 'links') view.openPanel('links') }}><Icon name="warning" />{many(old, 'linked number has', 'linked numbers have')} changed</button> : null}
    <span className="ao-slide-count">{slides === 0 ? 'No slides' : chosenSlides > 1 ? `${chosenSlides} slides chosen` : `Slide ${number} of ${slides}`}</span>
    <Press says="Notes" on={notes} onPress={() => { view.showNotes(!notes) }} />
    <div className="ao-zoom"><IconPress says="Zoom out" icon="minus" onPress={() => { run(view, 'zoomOut') }} /><Menu says="Zoom" shown={`${zoom}%`} items={[{ says: 'Fit the slide', on: fits, onPress: () => { view.setZoom('fit') } }, ...steps.map((step, i) => ({ says: `${Math.round(step * 100)}%`, on: !fits && Math.abs(step * 100 - zoom) < 0.5, lineAbove: i === 0, onPress: () => { view.setZoom(step) } }))]} /><IconPress says="Zoom in" icon="plus" onPress={() => { run(view, 'zoomIn') }} /></div>
  </div>
}
