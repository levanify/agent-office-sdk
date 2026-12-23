import { useState, type ReactNode } from 'react'
import { Chosen, Colours, Empty, Entry, Part, Press, Tick, usePart, Written } from '@office/draw/editor'
import type { Open } from './panel-fields.tsx'
import { MorphPanel } from './morph-panel.tsx'
import { ShowPanel } from './show-panel.tsx'
import { handoutGrids, printMaster } from '../model/print-master.ts'
import { setSlideNumbers, setBackground, setFooter, setSlide, setSlideSize, setPrintMaster } from './raw-edits.ts'
import { SlideGradient } from './slide-gradient.tsx'
import { inkFor, useTheme } from './theme-ink.ts'

function Canvas({ view }: Open): ReactNode {
  const { width, height } = view.deck.size
  const [wide, setWide] = useState(String(width)),
    [high, setHigh] = useState(String(height))
  const [resizePolicy, choose] = useState<'fit' | 'crop'>('fit')
  const w = Number(wide),
    h = Number(high),
    portrait = w <= h
  const valid = [w, h].every((n) => n >= 72 && n <= 4032)
  return (
    <Part title="Slide size">
      <Chosen
        says="Orientation"
        value={portrait ? 'portrait' : 'landscape'}
        options={[
          { value: 'portrait', says: 'Portrait' },
          { value: 'landscape', says: 'Landscape' },
        ]}
        onChoose={() => {
          setWide(high)
          setHigh(wide)
        }}
      />
      <div className="ao-pair">
        <Entry says="Slide width (pt)" kind="number" value={wide} onChange={setWide} />
        <Entry says="Slide height (pt)" kind="number" value={high} onChange={setHigh} />
      </div>
      <Chosen
        says="Resize content"
        value={resizePolicy}
        options={[
          { value: 'fit', says: 'Fit inside' },
          { value: 'crop', says: 'Crop to fill' },
        ]}
        onChoose={choose}
      />
      <p>
        {!valid
          ? 'Enter 72 to 4032 points for each dimension.'
          : resizePolicy === 'fit'
            ? 'Center the original slide on the new page. Text sizes stay the same.'
            : 'Content outside the page stays editable. Text sizes stay the same.'}
      </p>
      <Press
        says="Resize all slides"
        look="main"
        off={!valid || (w === width && h === height)}
        onPress={() => {
          view.edit([setSlideSize(w, h, resizePolicy)], 'Resize all slides')
        }}
      />
    </Part>
  )
}

function Counters({
  view,
  first,
  initialFormat,
  number,
}: Open & { readonly first: number; readonly initialFormat: string; readonly number: number }): ReactNode {
  const [begin, setBegin] = useState(String(first)),
    [format, setFormat] = useState(initialFormat),
    [all, changeAll] = useState(false)
  const start = Number(begin),
    validStart = /^\d+$/.test(begin) && start <= 1000000
  const validFormat = format.length <= 200 && format.split('{n}').length === 2 && !/[\r\n\v]/.test(format)
  return (
    <>
      <Entry says="Start numbering at" kind="number" value={begin} onChange={setBegin} />
      <Entry says="Number format" value={format} onChange={setFormat} />
      <p>
        {!validStart
          ? 'Enter a whole number from 0 to 1,000,000.'
          : !validFormat
            ? 'Use {n} once in up to 200 characters.'
            : 'This slide shows ' +
              format.replace('{n}', String(start + number - 1)) +
              '. The starting number applies to the entire deck.'}
      </p>
      <Tick says="Number all slides" on={all} onTurn={changeAll} />
      <Press
        says="Apply slide numbers"
        look="plain"
        off={!validStart || !validFormat}
        onPress={() => {
          view.edit(
            [
              setSlideNumbers({
                format,
                ...(first === start ? {} : { start }),
                ...(all ? {} : { slides: view.choice.slides }),
              }),
            ],
            'Apply slide numbers',
          )
        }}
      />
    </>
  )
}
export function SlidePanel({ view }: Open): ReactNode {
  const facts = usePart(view.followers, 'state', () => view.facts.slide),
    { canEdit, chosenSlides, number } = usePart(view.followers, 'state', () => view.look),
    theme = useTheme(view),
    off = !canEdit
  const canvas =
    canEdit && view.can('setSlideSize') ? (
      <Canvas key={view.deck.size.width + 'x' + view.deck.size.height} view={view} />
    ) : null
  if (facts === undefined)
    return (
      <>
        <Empty>This deck has no slides</Empty>
        {canvas}
      </>
    )
  const one = chosenSlides === 1,
    title = one ? `Slide ${number}` : `${chosenSlides} slides`,
    swatches = theme.map((t) => t.colour)
  const each = (to: Parameters<typeof setSlide>[1], says: string): void => {
      view.edit(
        view.choice.slides.map((s) => setSlide(s, to)),
        says,
      )
    },
    foot = (to: Parameters<typeof setFooter>[0], all: boolean, says: string): void => {
      view.edit([setFooter({ ...to, ...(all ? {} : { slides: view.choice.slides }) })], says)
    }
  return (
    <>
      <Part title={title}>
        <Chosen
          says="Layout"
          value={facts.layout}
          options={facts.layouts.map((name) => ({ value: name, says: name }))}
          off={off}
          onChoose={(layout) => {
            each({ layout }, 'Change the layout')
          }}
        />
        <div className="ao-row">
          <span>Background</span>
          <Colours
            says="Background colour"
            icon="fill"
            value={facts.background?.fill.kind === 'solid' ? facts.background.fill.ink.colour : undefined}
            none="As in the layout"
            off={off || !view.can('setBackground')}
            theme={swatches}
            onChoose={(colour) => {
              view.edit(
                [setBackground(view.choice.slides, colour === null ? null : inkFor(theme, colour))],
                'Background',
              )
            }}
          />
        </div>
        {facts.background === undefined ? null : (
          <SlideGradient view={view} source={facts.background.source} fill={facts.background.fill} />
        )}
        <label
          className="ao-press ao-choose-file"
          data-look="plain"
          data-off={off || !view.can('setBackground') ? 'yes' : undefined}
        >
          Picture as background
          <input
            type="file"
            accept="image/*"
            disabled={off || !view.can('setBackground')}
            onChange={(event) => {
              const [file] = event.currentTarget.files ?? []
              if (file !== undefined) view.putBackground(file)
              event.currentTarget.value = ''
            }}
          />
        </label>
        <Tick
          says="Leave out when presenting"
          on={facts.hidden}
          off={off}
          onTurn={(hidden) => {
            each({ hidden }, hidden ? 'Leave a slide out' : 'Show a slide again')
          }}
        />
      </Part>
      {canvas}
      <Part title="Slide show">
        <Chosen
          says="Transition"
          value={facts.transition ?? 'custom'}
          off={off}
          options={[
            ...(facts.transition === undefined ? [{ value: 'custom', says: 'Imported effect' }] : []),
            { value: 'none', says: 'None' },
            { value: 'fade', says: 'Fade' },
            { value: 'push', says: 'Push' },
            { value: 'wipe', says: 'Wipe' },
            { value: 'morph', says: 'Morph objects' },
          ]}
          onChoose={(transition) => {
            if (
              transition === 'none' ||
              transition === 'fade' ||
              transition === 'push' ||
              transition === 'wipe' ||
              transition === 'morph'
            )
              each({ transition }, 'Change transition')
          }}
        />
        <Chosen
          says="Transition speed"
          value={facts.transitionSpeed ?? 'fast'}
          off={off || facts.transition === 'none'}
          options={[
            { value: 'slow', says: 'Slow' },
            { value: 'med', says: 'Medium' },
            { value: 'fast', says: 'Fast' },
          ]}
          onChoose={(transitionSpeed) => {
            each({ transitionSpeed }, 'Change transition speed')
          }}
        />
        <Written
          says="Advance after seconds"
          value={facts.advanceMs === undefined || facts.advanceMs === null ? '' : String(facts.advanceMs / 1000)}
          off={off}
          hint="Manual"
          onDone={(value) => {
            const ms = Math.round(Number(value) * 1000)
            if (value.trim() === '') each({ advanceMs: null }, 'Advance manually')
            else if (Number.isSafeInteger(ms) && ms >= 100 && ms <= 86400000) each({ advanceMs: ms }, 'Set slide time')
            else view.say('Enter 0.1 to 86400 seconds or clear the field to advance manually')
          }}
        />
      </Part>
      {facts.transition === 'morph' ? <MorphPanel key={view.choice.slide} view={view} /> : null}
      <ShowPanel view={view} />
      <Part title="Footer">
        <Tick
          says="Slide number"
          on={facts.number}
          off={off}
          onTurn={(on) => {
            foot({ number: on }, false, 'Slide number')
          }}
        />
        {canEdit && view.can('setSlideNumbers') ? (
          <Counters
            view={view}
            key={JSON.stringify([number, facts.numbering])}
            first={facts.numbering.start}
            initialFormat={facts.numbering.format ?? '{n}'}
            number={number}
          />
        ) : null}
        <Tick
          says="Date"
          on={facts.date !== undefined}
          off={off}
          onTurn={(on) => {
            foot({ date: on }, false, 'Date')
          }}
        />
        <Written
          says="Text"
          value={facts.footer ?? ''}
          off={off}
          hint="No text"
          onDone={(text) => {
            foot({ text: text.trim() === '' ? null : text }, false, 'Footer text')
          }}
        />
        <div className="ao-sides">
          <Press
            says="Use on every slide"
            look="plain"
            off={off}
            onPress={() => {
              const format = facts.numbering.format
              view.edit(
                [
                  setFooter({ number: facts.number, date: facts.date !== undefined, text: facts.footer ?? null }),
                  ...(format === null || format === '{n}' || !view.can('setSlideNumbers')
                    ? []
                    : [setSlideNumbers({ format })]),
                ],
                'Footer on every slide',
              )
            }}
          />
        </div>
      </Part>
      {canEdit
        ? (['notes', 'handout'] as const).map((kind) => {
            const master = printMaster(view.deck, kind),
              name = kind === 'notes' ? 'Speaker notes' : 'Handouts'
            return (
              <Part key={kind} title={name + ' master'}>
                <Written
                  says={name + ' header'}
                  value={master.header}
                  off={off}
                  hint="No header"
                  onDone={(header) => {
                    view.edit([setPrintMaster(kind, { header })], name + ' header')
                  }}
                />
                <Written
                  says={name + ' footer'}
                  value={master.footer}
                  off={off}
                  hint="No footer"
                  onDone={(footer) => {
                    view.edit([setPrintMaster(kind, { footer })], name + ' footer')
                  }}
                />
                {kind === 'handout' ? (
                  <Chosen
                    says="Slides per handout"
                    value={String(master.slots)}
                    options={Object.keys(handoutGrids).map((value) => ({
                      value,
                      says: value === '3' ? '3 with lines' : value,
                    }))}
                    off={off}
                    onChoose={(value) => {
                      view.edit([setPrintMaster(kind, { slots: Number(value) })], 'Slides per handout')
                    }}
                  />
                ) : null}
              </Part>
            )
          })
        : null}
      <Part title="Section">
        {facts.begins ? (
          <>
            <Written
              says="Name"
              value={facts.section ?? ''}
              off={off}
              onDone={(name) => {
                const [slide] = view.choice.slides
                if (slide !== undefined && name.trim() !== '')
                  view.edit([setSlide(slide, { section: name })], 'Rename a section')
              }}
            />
            <div className="ao-sides">
              <Press
                says="Join with the section before"
                look="plain"
                off={off}
                onPress={() => {
                  const [slide] = view.choice.slides
                  if (slide !== undefined) view.edit([setSlide(slide, { section: null })], 'Remove a section')
                }}
              />
            </div>
          </>
        ) : (
          <>
            <p className="ao-quiet">
              {facts.section === undefined ? 'This deck has no sections' : `In "${facts.section}"`}
            </p>
            <div className="ao-sides">
              <Press
                says="Begin a section here"
                look="plain"
                off={off || !one}
                onPress={() => {
                  view.openDialog('section')
                }}
              />
            </div>
          </>
        )}
      </Part>
    </>
  )
}
