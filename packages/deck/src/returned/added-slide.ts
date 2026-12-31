import { Schema } from 'effect'
import { UserText } from '@office/core'
import { isElement, type Element } from '@office/ooxml'
import { addingPart, type DeckChange } from '../model/changes.ts'
import type { SlideId } from '../model/ids.ts'
import { notesChanges, notesOf } from '../model/notes.ts'
import { treePart } from '../model/parts.ts'
import { isShape, mapTree } from '../model/shape-tree.ts'
import { layoutRelation, pathForSlide, slideType } from '../model/slide-copy.ts'
import type { SlideEntry } from '../model/slides.ts'
import { sectionAfter } from '../model/sections.ts'
import { arrivingShape } from './arriving-shape.ts'
import { inOurNames } from './paired-slides.ts'
import type { SeenSlide } from './seen-slide.ts'
import { layoutFor } from './taken-design.ts'
import type { Upload } from './taken-shape.ts'

export function addedSlide(upload: Upload, came: SeenSlide, id: SlideId, after: SlideId | 'start'): void {
  const { taking, parts } = upload,
    path = Schema.decodeUnknownSync(UserText)(pathForSlide(id)),
    named = inOurNames(came.tree, [], new Set(), taking.context),
    changes: DeckChange[] = [],
    layout = came.around.layoutPath === undefined ? undefined : layoutFor(upload, came.around.layoutPath)
  const tree: Element = mapTree(named.tree, (root) => ({
    ...root,
    children: root.children.map((c) => {
      if (!isElement(c) || !isShape(c)) return c
      const arrived = arrivingShape(upload, id, c, came.around.slide)
      changes.push(...arrived.changes)
      return arrived.shape
    }),
  }))
  const brought = parts.bring(tree),
    entry: SlideEntry = { id, path, section: sectionAfter(taking.work, after) }
  taking.put(
    'addSlide',
    [
      ...(layout?.changes ?? []),
      ...brought.changes,
      ...changes.filter((c) => c.kind !== 'link'),
      addingPart(path, treePart(slideType, brought.tree, layout === undefined ? [] : [layoutRelation(layout.path)])),
      { kind: 'addSlide', entry, after },
      ...changes.filter((c) => c.kind === 'link'),
    ],
    'a new slide',
  )
  const notes = notesOf(upload.came, came.entry.path)
  if (notes.trim() !== '' && taking.work.slide(id) !== undefined)
    taking.put('setNotes', notesChanges(taking.work, path, notes, taking.context), 'the notes of a new slide')
}
