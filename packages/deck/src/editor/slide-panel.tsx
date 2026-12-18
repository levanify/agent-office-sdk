import type { ReactNode } from 'react'
import { Colours, Press, usePart } from '@office/draw/editor'
import { Chosen, Empty, Part, Tick, Written, type Open } from './panel-fields.tsx'
import { setBackground, setFooter, setSlide } from './raw-edits.ts'
import { inkFor, useTheme } from './theme-ink.ts'

export function SlidePanel({ view }: Open): ReactNode {
  const facts = usePart(view.followers, 'state', () => view.facts.slide), { canEdit, chosenSlides, number } = usePart(view.followers, 'state', () => view.look), theme = useTheme(view), off = !canEdit
  if (facts === undefined) return <Empty>This deck has no slides</Empty>
  const one = chosenSlides === 1, title = one ? `Slide ${number}` : `${chosenSlides} slides`, swatches = theme.map((t) => t.colour)
  const each = (to: Parameters<typeof setSlide>[1], says: string): void => { view.edit(view.choice.slides.map((s) => setSlide(s, to)), says) }, foot = (to: Parameters<typeof setFooter>[0], all: boolean, says: string): void => { view.edit([setFooter({ ...to, ...(all ? {} : { slides: view.choice.slides }) })], says) }
  return <>
    <Part title={title}>
      <Chosen says="Layout" value={facts.layout} options={facts.layouts.map((name) => ({ value: name, says: name }))} off={off} onChoose={(layout) => { each({ layout }, 'Change the layout') }} />
      <div className="ao-row"><span>Background{facts.background === 'other' ? ', a gradient or a picture' : ''}</span><Colours says="Background colour" icon="fill" value={facts.background === 'other' ? undefined : facts.background} none="As in the layout" off={off} theme={swatches} onChoose={(colour) => { view.edit([setBackground(view.choice.slides, colour === null ? null : inkFor(theme, colour))], 'Background') }} /></div>
      <label className="ao-press ao-choose-file" data-look="plain" data-off={off ? 'yes' : undefined}>Picture as background<input type="file" accept="image/*" disabled={off} onChange={(event) => { const [file] = event.currentTarget.files ?? []; if (file !== undefined) view.putBackground(file); event.currentTarget.value = '' }} /></label>
      <Tick says="Leave out when presenting" on={facts.hidden} off={off} onTurn={(hidden) => { each({ hidden }, hidden ? 'Leave a slide out' : 'Show a slide again') }} />
    </Part>
    <Part title="Footer">
      <Tick says="Slide number" on={facts.number} off={off} onTurn={(on) => { foot({ number: on }, false, 'Slide number') }} />
      <Tick says="Date" on={facts.date !== undefined} off={off} onTurn={(on) => { foot({ date: on }, false, 'Date') }} />
      <Written says="Text" value={facts.footer ?? ''} off={off} hint="No text" onDone={(text) => { foot({ text: text.trim() === '' ? null : text }, false, 'Footer text') }} />
      <div className="ao-sides"><Press says="Use on every slide" look="plain" off={off} onPress={() => { foot({ number: facts.number, date: facts.date === undefined ? false : true, text: facts.footer ?? null }, true, 'Footer on every slide') }} /></div>
    </Part>
    <Part title="Section">
      {facts.begins ? <><Written says="Name" value={facts.section ?? ''} off={off} onDone={(name) => { const [slide] = view.choice.slides; if (slide !== undefined && name.trim() !== '') view.edit([setSlide(slide, { section: name })], 'Rename a section') }} /><div className="ao-sides"><Press says="Join with the section before" look="plain" off={off} onPress={() => { const [slide] = view.choice.slides; if (slide !== undefined) view.edit([setSlide(slide, { section: null })], 'Remove a section') }} /></div></>
        : <><p className="ao-quiet">{facts.section === undefined ? 'This deck has no sections' : `In "${facts.section}"`}</p><div className="ao-sides"><Press says="Begin a section here" look="plain" off={off || !one} onPress={() => { view.openDialog('section') }} /></div></>}
    </Part>
  </>
}
