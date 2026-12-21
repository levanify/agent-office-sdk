import type { ReactNode } from 'react'
import { IconPress, Press, usePart, useRead } from '@office/draw/editor'
import { contentsIn } from '../model/contents.ts'
import { headingsOf } from '../model/headings.ts'
import { Empty, Part, type Open } from './panel-fields.tsx'
import { insertContents, moveBlocks, updateContents } from './raw-edits.ts'
import { sectionBlocks } from './section-blocks.ts'

export function OutlinePanel({ view }: Open): ReactNode {
  const headings = useRead(view.host, ({ reader }) => headingsOf(reader).map(({ block, text, level, label }) => ({ block: String(block), text, level, label }))), contents = useRead(view.host, ({ reader }) => contentsIn(reader).length), canEdit = usePart(view.followers, 'state', () => view.canEdit), pages = usePart(view.followers, 'frame', () => view.pageNumbers), here = usePart(view.followers, 'state', () => view.headingNow)
  const folded = usePart(view.followers, 'state', () => view.folded), hidden = usePart(view.followers, 'state', () => view.hidden)
  const move = (block: string, by: 1 | -1): void => { const made = sectionBlocks(view.doc, block, by); if (made !== undefined && view.edit([moveBlocks(made.blocks, made.where)], 'Move a part of the document')) view.goToPlace(block) }
  if (headings.length === 0) return <Empty>No headings yet. Give a line the style Heading 1 to see it here</Empty>
  return <>
    <div className="ao-panel-part ao-list ao-outline">{headings.filter((h) => hidden?.has(h.block) !== true).map((h) => <div key={h.block} className="ao-outline-line" data-level={Math.min(h.level, 5)}>
      <button type="button" className="ao-outline-fold" aria-expanded={!folded.has(h.block)} aria-label={`${folded.has(h.block) ? 'Expand' : 'Collapse'} ${h.text}`} onClick={() => { view.fold(h.block, !folded.has(h.block)) }}>{folded.has(h.block) ? '▸' : '▾'}</button>
      <button type="button" className="ao-jump" aria-current={h.block === here} onClick={() => { view.goToPlace(h.block) }}><b>{h.label === '' ? '' : `${h.label} `}{h.text}</b><em>{pages.get(h.block) ?? ''}</em></button>
      {canEdit ? <span className="ao-outline-keys"><IconPress says="Move this part up" icon="top" onPress={() => { move(h.block, -1) }} /><IconPress says="Move this part down" icon="bottom" onPress={() => { move(h.block, 1) }} /></span> : null}
    </div>)}</div>
    {canEdit ? <Part title="Table of contents">{contents === 0 ? <Press says="Put one at the start" look="plain" onPress={() => { view.edit([insertContents('start', 1, 3, 'Contents')], 'Add a table of contents') }} /> : <Press says="Update the headings and pages" look="plain" onPress={() => { view.edit(Array.from({ length: contents }, (_, i) => updateContents({ contents: `contents ${i + 1}` })), 'Update the table of contents') }} />}</Part> : null}
  </>
}
