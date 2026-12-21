import type { FontBook } from '@office/draw'
import {
  cameBack,
  changed,
  changeFor,
  common,
  copy,
  countsPages,
  differences,
  doc,
  documentPages,
  endings,
  fitsNoMore,
  guarded,
  halvesOf,
  links,
  linksShown,
  markOf,
  overWhatIsThere,
  pages,
  placeOf,
  read,
  readOffice,
  searchEntries,
  seenPage,
  shownAt,
  signedBy,
  snapshotFor,
  valueAt,
  withoutNumbers,
  writeOffice,
  type Doc,
  type DocReader,
  type DocumentPages,
} from '@office/doc'
import { serve, type Served } from '../artifacts/open-file.ts'
import { citedFiles } from './cited-files.ts'

const mostToNumber = 4_000
export function documents(fonts: FontBook): Served<'document'> {
  const laid = new WeakMap<DocReader, { readonly version: number; readonly pages: DocumentPages }>()
  const pagesOf = (file: DocReader): DocumentPages => {
    const known = laid.get(file)
    if (known?.version === file.version) return known.pages
    const made = documentPages(file, fonts, known?.pages)
    laid.set(file, { version: file.version, pages: made })
    return made
  }
  const numbersFor = (file: DocReader, what: 'outline' | 'content'): DocumentPages | undefined =>
    file.blocks.length <= mostToNumber && (what === 'outline' || countsPages(file)) ? pagesOf(file) : undefined
  return serve<DocReader, Doc, 'document'>({
    name: 'document',
    core: doc,
    common,
    endings,
    readOffice,
    writeOffice: (file, ask) =>
      writeOffice(file, {
        ...ask,
        copy: ask.copy === 'refresh' ? 'full' : ask.copy,
        pageOf: (block) => pagesOf(file).numberOf(block),
      }),
    read: (file, ask) =>
      read(
        file,
        ask,
        ask.what === 'outline'
          ? numbersFor(file, 'outline')
          : ask.what === 'content' || ask.what === 'object'
            ? numbersFor(file, 'content')
            : undefined,
      ),
    searchEntries: (file) => searchEntries(file, numbersFor(file, 'content')),
    pages: (file, place) => pages(file, place, pagesOf(file)),
    seen: (file, place) => seenPage(file, place, pagesOf(file)),
    cameBack,
    halvesOf,
    overWhatIsThere,
    placeOf,
    shownAt,
    valueAt,
    marks: (file) => (place) => markOf(file, place),
    links,
    linksShown,
    cites: citedFiles,
    withoutNumbers,
    differences,
    changed: (file, recorded, asked) => ({
      ...changed(file, recorded, asked),
      errors: file.blocks.length <= mostToNumber ? fitsNoMore(file, recorded, fonts, () => pagesOf(file)) : [],
    }),
    guarded,
    copy,
    snapshotFor,
    signedBy,
    changeFor,
  })
}
