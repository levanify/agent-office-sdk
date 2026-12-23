import { WatermarkPanel } from './watermark-panel.tsx'
import { useState, type ReactNode } from 'react'
import { Press, usePart, useRead } from '@office/draw/editor'
import { edgesOf, type EdgeSaid } from './edge-facts.ts'
import { Amount, Chosen, Part, Tick, type Open } from './panel-fields.tsx'
import { setHeaderFooter, setPageNumbers } from './raw-edits.ts'

const onPages = [
    { value: 'others', says: 'Usual pages' },
    { value: 'first', says: 'The first page only' },
    { value: 'even', says: 'Even pages' },
  ] as const,
  looks = [
    { value: '1', says: '1, 2, 3' },
    { value: 'i', says: 'i, ii, iii' },
    { value: 'I', says: 'I, II, III' },
    { value: 'a', says: 'a, b, c' },
    { value: 'A', says: 'A, B, C' },
  ] as const
type Pages = (typeof onPages)[number]['value']
const places = [
  { value: 'left', says: 'Left' },
  { value: 'centre', says: 'Centre' },
  { value: 'right', says: 'Right' },
] as const
export function EdgesPanel({ view }: Open): ReactNode {
  const { section, canEdit } = usePart(view.followers, 'state', () => view.lookShown),
    facts = useRead(view.host, ({ reader }) => edgesOf(reader, section)),
    [all, setAll] = useState(true),
    [pages, setPages] = useState<Pages>('others'),
    [align, setAlign] = useState<(typeof places)[number]['value']>('right'),
    where = all || facts.count === 1 ? 'all' : `section ${section}`,
    off = !canEdit
  const write = (
    kind: 'header' | 'footer',
    content: readonly Readonly<Record<string, unknown>>[] | 'previous' | null,
    says: string,
  ): void => {
    if (view.edit([setHeaderFooter(where, kind, pages, content)], says) && Array.isArray(content))
      view.enterEdge(kind, pages)
  }
  const part = (kind: 'header' | 'footer', title: string): ReactNode => {
    const there: EdgeSaid = facts[kind][pages],
      name = kind === 'header' ? 'the header' : 'the footer'
    return (
      <Part title={title}>
        <p className={there.text === '' ? 'ao-quiet' : 'ao-sample-words'}>
          {!there.own
            ? pages === 'others'
              ? 'There is none yet'
              : 'Same as the usual pages'
            : there.text === ''
              ? 'It is empty'
              : there.text}
        </p>
        {there.follows ? <p className="ao-quiet">It comes from the section before</p> : null}
        <div className="ao-sides">
          {there.own ? (
            <Press
              says={canEdit ? 'Change it on the page' : 'Show it'}
              look="plain"
              onPress={() => {
                view.enterEdge(kind, pages)
              }}
            />
          ) : (
            <Press
              says="Write one"
              look="plain"
              off={off}
              onPress={() => {
                write(kind, [{ paragraph: '' }], `Write ${name}`)
              }}
            />
          )}
          <Press
            says="Page number"
            look="plain"
            off={off}
            onPress={() => {
              write(kind, [...there.kept, { paragraph: [{ field: 'page' }], style: { align } }], 'Page numbers')
            }}
          />
          <Press
            says="Page 1 of 9"
            look="plain"
            off={off}
            onPress={() => {
              write(
                kind,
                [
                  ...there.kept,
                  {
                    paragraph: [{ text: 'Page ' }, { field: 'page' }, { text: ' of ' }, { field: 'pages' }],
                    style: { align },
                  },
                ],
                'Page numbers',
              )
            }}
          />
          {where !== 'all' && section > 1 && there.own && !there.follows ? (
            <Press
              says="Same as the section before"
              look="plain"
              off={off}
              onPress={() => {
                write(kind, 'previous', 'Follow the section before')
              }}
            />
          ) : null}
          {there.own && there.text !== '' ? (
            <Press
              says="Empty it"
              look="plain"
              off={off}
              onPress={() => {
                write(kind, null, `Empty ${name}`)
              }}
            />
          ) : null}
        </div>
      </Part>
    )
  }
  return (
    <>
      <Part title="Which pages">
        <Chosen says="Pages" value={pages} options={onPages} onChoose={setPages} />
        {facts.count === 1 ? null : <Tick says="In all sections" on={all} onTurn={setAll} />}
        <Chosen says="Page numbers stand" value={align} options={places} off={off} onChoose={setAlign} />
      </Part>
      {part('header', 'Header')}
      {part('footer', 'Footer')}
      <WatermarkPanel view={view} where={where} section={section} off={off} />
      <Part title="How pages are counted">
        <Chosen
          says="Numbers look like"
          value={facts.look}
          options={looks}
          off={off}
          onChoose={(look) => {
            view.edit([setPageNumbers(where === 'all' ? undefined : where, { look })], 'Look of page numbers')
          }}
        />
        <Tick
          says={section === 1 ? 'Begin at a number of my own' : 'Begin again in this section'}
          on={facts.start !== undefined}
          off={off}
          onTurn={(on) => {
            view.edit([setPageNumbers(`section ${section}`, { start: on ? 1 : null })], 'First page number')
          }}
        />
        {facts.start === undefined ? null : (
          <Amount
            says="First number"
            value={facts.start}
            off={off}
            least={0}
            most={32767}
            onDone={(start) => {
              view.edit([setPageNumbers(`section ${section}`, { start: Math.round(start) })], 'First page number')
            }}
          />
        )}
      </Part>
      <p className="ao-quiet ao-panel-part">You can also double-click the top or the bottom of a page to write there</p>
    </>
  )
}
