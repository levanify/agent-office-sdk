import type { FontBook } from '@office/draw'
import {
  cameBack, changed, changeFor, common, copy, countsPages, differences, doc, documentPages, endings, guarded, halvesOf, links, linksShown, markOf, overWhatIsThere, pages, placeOf, read, readOffice, searchEntries, shownAt, signedBy, snapshotFor, valueAt, writeOffice, type Doc, type DocReader, type DocumentPages,
} from '@office/doc'
import { serve, type Served } from '../artifacts/open-file.ts'
import { citedFiles } from './cited-files.ts'

const mostToNumber = 4_000
export function documents(fonts: FontBook): Served {
  const laid = new WeakMap<DocReader, { readonly version: number; readonly pages: DocumentPages }>()
  const pagesOf = (file: DocReader): DocumentPages => {
    const known = laid.get(file)
    if (known?.version === file.version) return known.pages
    const made = documentPages(file, fonts, known?.pages)
    laid.set(file, { version: file.version, pages: made })
    return made
  }
  return serve<DocReader, Doc>({
    name: 'document', core: doc, common, endings, readOffice, writeOffice: (file, ask) => writeOffice(file, { ...ask, pageOf: (block) => pagesOf(file).numberOf(block) }),
    read: (file, ask) => read(file, ask, (ask.what === 'outline' || (ask.what === 'content' && countsPages(file))) && file.blocks.length <= mostToNumber ? pagesOf(file) : undefined), searchEntries, pages: (file, place) => pages(file, place, pagesOf(file)),
    cameBack, halvesOf, overWhatIsThere, placeOf, shownAt, valueAt, marks: (file) => (place) => markOf(file, place), links, linksShown, cites: citedFiles, changed, differences, guarded, copy, snapshotFor, signedBy, changeFor,
  })
}
