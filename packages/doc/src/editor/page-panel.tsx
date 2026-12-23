import { FootnotePanel } from './footnote-panel.tsx'
import { wordPolicy } from '../model/hyphenation.ts'
import { WordBreakPanel } from './word-break-panel.tsx'
import { useState, type ReactNode } from 'react'
import { Press, usePart, useRead } from '@office/draw/editor'
import { frameOf } from '../model/page-frame.ts'
import { PageFramePanel } from './page-frame-panel.tsx'
import { bindingOf, mirroredMargins, pageShape } from '../model/measures.ts'
import { LineNumberPanel } from './line-number-panel.tsx'
import { paperNames } from './names.data.ts'
import { Amount, Chosen, Part, Tick, type Open } from './panel-fields.tsx'
import { setSection } from './raw-edits.ts'

const directions = [
    { value: 'portrait', says: 'Portrait' },
    { value: 'landscape', says: 'Landscape' },
  ] as const,
  sizes = [
    { name: 'A3', wide: 841.9, high: 1190.55 },
    { name: 'A4', wide: 595.3, high: 841.9 },
    { name: 'A5', wide: 419.55, high: 595.3 },
    { name: 'Letter', wide: 612, high: 792 },
    { name: 'Legal', wide: 612, high: 1008 },
  ] as const
const starts = [
    { value: 'next page', says: 'On the next page' },
    { value: 'same page', says: 'On the same page' },
    { value: 'even page', says: 'On an even page' },
    { value: 'odd page', says: 'On an odd page' },
  ] as const,
  inFile = { nextPage: 'next page', continuous: 'same page', evenPage: 'even page', oddPage: 'odd page' } as const
const paperOf = (width: number, height: number): string => {
  const short = Math.min(width, height),
    long = Math.max(width, height)
  return sizes.find((s) => Math.abs(s.wide - short) < 2 && Math.abs(s.high - long) < 2)?.name ?? 'own'
}
export function PagePanel({ view }: Open): ReactNode {
  const { section, canEdit } = usePart(view.followers, 'state', () => view.lookShown),
    [all, setAll] = useState(false),
    off = !canEdit
  const { shape, binding, frame, count, start, mirror, policy } = useRead(view.host, ({ reader }) => {
    const one = reader.sections.find((s) => s.number === section) ?? reader.sections.at(-1),
      properties = one?.properties ?? { name: 'w:sectPr', attributes: {}, children: [] },
      type = one?.properties.children.find((c) => typeof c !== 'string' && c.name === 'w:type')
    return {
      policy: wordPolicy(reader.tree(reader.related('settings') ?? '')),
      mirror: mirroredMargins(reader),
      shape: pageShape(properties),
      binding: bindingOf(properties),
      frame: frameOf(properties, reader.formatting.sheet.theme),
      count: reader.sections.length,
      start: typeof type === 'object' ? type.attributes['w:val'] : undefined,
    }
  })
  const set = (how: Readonly<Record<string, unknown>>, says: string): void => {
      view.edit([setSection(all || count === 1 ? 'all' : `section ${section}`, how)], says)
    },
    paper = paperOf(shape.width, shape.height),
    direction = shape.width > shape.height ? 'landscape' : 'portrait',
    begins = Object.entries(inFile).find(([name]) => name === start)?.[1] ?? 'next page'
  const margin = (says: string, name: 'top' | 'bottom' | 'left' | 'right' | 'header' | 'footer'): ReactNode => (
    <Amount
      says={says}
      value={name === 'left' || name === 'right' ? binding[name] : shape[name]}
      unit="pt"
      off={off}
      least={0}
      most={1500}
      onDone={(n) => {
        set({ margins: { [name]: n } }, 'Margins')
      }}
    />
  )
  return (
    <>
      {count === 1 ? null : (
        <Part title={`Section ${section} of ${count}`}>
          <Tick says="Change all sections" on={all} onTurn={setAll} />
        </Part>
      )}
      <Part title="Paper">
        <div className="ao-pair">
          <Chosen
            says="Size"
            value={paper}
            options={[...paperNames.map((value) => ({ value, says: value })), { value: 'own', says: 'Own size' }]}
            off={off}
            onChoose={(name) => {
              if (name !== 'own') set({ paper: name }, 'Paper size')
            }}
          />
          <Chosen
            says="Direction"
            value={direction}
            options={directions}
            off={off}
            onChoose={(to) => {
              set({ direction: to }, 'Direction of the page')
            }}
          />
        </div>
        <div className="ao-pair">
          <Amount
            says="Width"
            value={shape.width}
            unit="pt"
            off={off}
            least={72}
            most={1584}
            onDone={(width) => {
              set({ paper: { width, height: shape.height } }, 'Paper size')
            }}
          />
          <Amount
            says="Height"
            value={shape.height}
            unit="pt"
            off={off}
            least={72}
            most={1584}
            onDone={(height) => {
              set({ paper: { width: shape.width, height } }, 'Paper size')
            }}
          />
        </div>
      </Part>
      <Part title="Margins">
        <div className="ao-pair">
          {margin('Top', 'top')}
          {margin('Bottom', 'bottom')}
          {margin(mirror ? 'Inside' : 'Left', 'left')}
          {margin(mirror ? 'Outside' : 'Right', 'right')}
          {margin('Header from the edge', 'header')}
          {margin('Footer from the edge', 'footer')}
        </div>
        <Tick
          says="Mirror margins throughout the document"
          on={mirror}
          off={off}
          onTurn={(on) => {
            view.edit([setSection('all', { mirror: on })], 'Mirror margins')
          }}
        />
      </Part>
      <PageFramePanel view={view} binding={binding} frame={frame} off={off} set={set} />
      <WordBreakPanel view={view} off={off} policy={policy} />
      <Part title="Columns">
        <div className="ao-pair">
          <Amount
            says="How many"
            value={shape.columns.length}
            off={off}
            least={1}
            most={8}
            onDone={(n) => {
              set({ columns: Math.round(n) }, 'Columns')
            }}
          />
          <Amount
            says="Space between"
            value={shape.columns[0]?.after ?? 0}
            unit="pt"
            off={off || shape.columns.length < 2}
            least={0}
            most={400}
            onDone={(between) => {
              set({ between }, 'Space between columns')
            }}
          />
        </div>
        <Tick
          says="A line between them"
          on={shape.line}
          off={off || shape.columns.length < 2}
          onTurn={(line) => {
            set({ line }, 'Line between columns')
          }}
        />
      </Part>
      <FootnotePanel kind="footnote" view={view} section={section} all={all || count === 1} off={off} />
      <FootnotePanel kind="endnote" view={view} section={section} all={all || count === 1} off={off} />
      <LineNumberPanel view={view} section={section} all={all || count === 1} off={off} />
      <Part title="Sections">
        {section === 1 ? null : (
          <Chosen
            says="This section begins"
            value={begins}
            options={starts}
            off={off}
            onChoose={(to) => {
              set({ starts: to }, 'Where a section begins')
            }}
          />
        )}
        {canEdit ? (
          <div className="ao-sides">
            <Press
              says="Begin a new section here"
              look="plain"
              onPress={() => {
                view.openDialog('section')
              }}
            />
          </div>
        ) : null}
      </Part>
    </>
  )
}
