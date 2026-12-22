import { HierarchyPanel } from './hierarchy-panel.tsx'
import { diagramDetails } from '../model/word-hierarchy.ts'
import { drawingDetails } from '../model/word-drawing.ts'
import { DrawingPanel } from './drawing-panel.tsx'
import type { ReactNode } from 'react'
import { chartFacts, ChartPanel, Press, usePart, useRead } from '@office/draw/editor'
import { chartsRead } from '../model/charts.ts'
import { deletePicture } from './command-edits.ts'
import { run } from './commands.ts'
import { Chosen, Amount, Empty, Part, Writing, type Open } from './panel-fields.tsx'
import { pictureFacts } from './pictures-on-page.ts'
import { cropPicture, setPosition } from './raw-edits.ts'

function ChartPart({ view, chart, off }: Open & { readonly chart: string; readonly off: boolean }): ReactNode {
  const facts = useRead(view.host, ({ reader }) => chartFacts(chartsRead(reader), chart)),
    { theme } = usePart(view.followers, 'state', () => view.styles)
  return facts === undefined ? null : (
    <ChartPanel
      facts={facts}
      chart={chart}
      off={off}
      theme={theme}
      send={(edits, says) => view.edit(edits, says)}
      source={
        <div className="ao-sides">
          <Press
            says="Take them from a spreadsheet"
            look="plain"
            off={off}
            onPress={() => {
              view.openDialog('chartCells')
            }}
          />
        </div>
      }
    />
  )
}
const wraps = [
  { value: 'inline', says: 'In line with text' },
  { value: 'square', says: 'Square' },
  { value: 'topBottom', says: 'Above and below' },
  { value: 'front', says: 'In front of text' },
  { value: 'behind', says: 'Behind text' },
] as const
const edges = [
  ['left', 'Left'],
  ['right', 'Right'],
  ['top', 'Top'],
  ['bottom', 'Bottom'],
] as const
export function PicturePanel({ view }: Open): ReactNode {
  const { picture, chart, canEdit } = usePart(view.followers, 'state', () => view.lookShown),
    facts = useRead(view.host, ({ reader }) => (picture === undefined ? undefined : pictureFacts(reader, picture)))
  const drawing = useRead(view.host, ({ reader }) =>
    picture === undefined || chart || facts?.picture ? undefined : drawingDetails(reader, picture),
  )
  const tree = useRead(view.host, ({ reader }) =>
    picture === undefined || chart || facts?.picture || drawing !== undefined
      ? undefined
      : diagramDetails(reader, picture),
  )
  if (picture !== undefined && tree)
    return (
      <HierarchyPanel
        key={picture}
        view={view}
        picture={picture}
        tree={tree}
        off={!canEdit || !view.can('diagram') || facts?.locked === true}
      />
    )
  if (picture === undefined || facts === undefined) return <Empty>Click a picture or a chart first</Empty>
  if (drawing !== undefined)
    return (
      <DrawingPanel key={picture} item={drawing} view={view} picture={picture} off={!canEdit || !view.can('drawing')} />
    )
  const off = !canEdit,
    still = off || facts.locked,
    set = (how: Readonly<Record<string, unknown>>, says: string): void => {
      view.edit([setPosition([picture], how)], says)
    }
  return (
    <>
      {chart ? <ChartPart view={view} chart={picture} off={off} /> : null}
      <Part title="Size">
        <div className="ao-pair">
          <Amount
            says="Width"
            value={facts.width}
            unit="pt"
            off={still}
            least={1}
            most={1584}
            onDone={(width) => {
              set({ width }, 'Size of a picture')
            }}
          />
          <Amount
            says="Height"
            value={facts.height}
            unit="pt"
            off={still}
            least={1}
            most={1584}
            onDone={(height) => {
              set({ height }, 'Size of a picture')
            }}
          />
        </div>
        {facts.locked ? (
          <p className="ao-quiet">Its size is locked in the file</p>
        ) : (
          <p className="ao-quiet">It keeps its proportions. Drag a side to change only that</p>
        )}
        {facts.turns ? (
          <div className="ao-sides">
            <Press
              says="Turn left"
              look="plain"
              off={off}
              onPress={() => {
                set({ rotation: facts.rotation - 90 }, 'Turn a picture')
              }}
            />
            <Press
              says="Turn right"
              look="plain"
              off={off}
              onPress={() => {
                set({ rotation: facts.rotation + 90 }, 'Turn a picture')
              }}
            />
            <Press
              says="Mirror"
              look="plain"
              off={off}
              onPress={() => {
                set({ flipH: !facts.mirrored }, 'Mirror a picture')
              }}
            />
          </div>
        ) : null}
      </Part>
      {facts.picture ? (
        <Part title="Position">
          <Chosen
            says="Text wrapping"
            value={facts.wrap}
            off={off || facts.fixed}
            options={
              facts.wrap === 'through' || facts.wrap === 'tight'
                ? [
                    { value: facts.wrap, says: facts.wrap === 'through' ? 'Through (imported)' : 'Tight (imported)' },
                    ...wraps,
                  ]
                : wraps
            }
            onChoose={(wrap) => {
              if (wrap !== 'tight' && wrap !== 'through') set({ wrap }, 'Wrap text around a picture')
            }}
          />
          {facts.fixed ? (
            <p className="ao-quiet">This picture is locked in place</p>
          ) : (
            <p className="ao-quiet">Changing wrapping keeps the paragraph and resets page offsets.</p>
          )}
        </Part>
      ) : null}
      {facts.picture ? (
        <Part title="Cut off, in percent">
          <div className="ao-pair">
            {edges.map(([name, says]) => (
              <Amount
                key={name}
                says={says}
                value={Math.round(facts.crop[name] * 1000) / 10}
                unit="%"
                off={off}
                least={0}
                most={95}
                onDone={(n) => {
                  view.edit([cropPicture(picture, { [name]: n / 100 })], 'Crop a picture')
                }}
              />
            ))}
          </div>
        </Part>
      ) : null}
      <Part title="What it shows">
        <p className="ao-quiet">For people who cannot see it</p>
        <Writing
          key={facts.description}
          says="Description"
          button="Save"
          initialText={facts.description}
          off={off}
          onSave={(description) => view.edit([setPosition([picture], { description })], 'Describe a picture')}
        />
      </Part>
      {canEdit ? (
        <div className="ao-panel-part">
          <div className="ao-sides">
            {facts.picture ? (
              <Press
                says="Replace"
                look="plain"
                onPress={() => {
                  view.openDialog('picture')
                }}
              />
            ) : null}
            {chart ? (
              <Press
                says="Duplicate"
                look="plain"
                onPress={() => {
                  run(view, 'copyChart')
                }}
              />
            ) : null}
            <Press
              says="Caption"
              look="plain"
              onPress={() => {
                view.openDialog('caption')
              }}
            />
            <Press
              says="Delete"
              look="danger"
              onPress={() => {
                deletePicture(view, picture)
              }}
            />
          </div>
        </div>
      ) : null}
    </>
  )
}
