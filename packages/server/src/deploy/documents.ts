import { isRefusal } from '@office/core'
import type { FontBook } from '@office/draw'
import {
  cameBack,
  convertDocument,
  changed,
  changeFor,
  common,
  compareDocuments,
  copy,
  countsPages,
  differences,
  doc,
  documentPages,
  endings,
  fitsNoMore,
  guarded,
  halvesOf,
  leftUnmarked,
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
  openSnapshot,
  shownAt,
  signedBy,
  snapshotFor,
  trackComparison,
  valueAt,
  withoutNumbers,
  unmarkedNotes,
  writeOffice,
  type BlockId,
  type Doc,
  type DocReader,
  type DocumentPages,
} from '@office/doc'
import { serve, type Served } from '../artifacts/open-file.ts'
import { citedFiles } from './cited-files.ts'

const mostToNumber = 4_000
const collapsing =
  'Editors can start document.collapse with the current revision. Set expanded on a headingId from this outline using the session and sequence. The fold is private to that session.'
const inspecting =
  'An object read of "Page setup of section 1" gives the paper, margins, columns and running heads. "Word count of Document" counts a document, heading or paragraph.'
const proofing =
  'Editors can read the object "Proofing en-US of Document", or en-GB, for corrections. Pass the id of one to setText as "at" with its replacement.'
export function documents(fonts: FontBook): Served<'document'> {
  const boundaries = {
    characters: new Intl.Segmenter('en', { granularity: 'grapheme' }),
    words: new Intl.Segmenter('en', { granularity: 'word' }),
  }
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
  const counted = (file: DocReader) => ({
    pageOf: (block: BlockId) => pagesOf(file).numberOf(block),
    countersAt: (block: BlockId) => pagesOf(file).countersAt(block),
    pageCount: () => pagesOf(file).count,
  })
  return serve<DocReader, Doc, 'document'>({
    name: 'document',
    core: doc,
    common,
    endings,
    readOffice,
    writeOffice: (file, ask) =>
      writeOffice(file, { ...ask, copy: ask.copy === 'refresh' ? 'full' : ask.copy, ...counted(file) }),
    convert: (file, format, { copy, cut, title }) =>
      convertDocument(file, format, {
        ...(cut === undefined ? {} : { cut }),
        ...(title === undefined ? {} : { title }),
        copy: copy === 'full' || copy === 'refresh' ? 'full' : 'clean',
        ...counted(file),
      }),
    read: (file, ask) => {
      const result = read(
        file,
        { ...ask, boundaries },
        ask.what === 'outline'
          ? numbersFor(file, 'outline')
          : ask.what === 'content' || ask.what === 'object'
            ? numbersFor(file, 'content')
            : undefined,
        (reader) => (reader.blocks.length <= mostToNumber ? pagesOf(reader) : undefined),
      )
      if (isRefusal(result) || ask.what !== 'outline' || ask.place !== undefined || ask.after !== undefined)
        return result
      const edits = ask.role === 'owner' || ask.role === 'editor'
      return { ...result, notes: [inspecting, ...(edits ? [collapsing, proofing, ...unmarkedNotes(file)] : [])] }
    },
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
    comparing: {
      between: (left, right, categories) => {
        const { differences: all, notCompared } = compareDocuments(openSnapshot(left), openSnapshot(right), categories)
        return { differences: all.map((d) => ({ ...d, place: d.right ?? d.left ?? '' })), notCompared }
      },
      tracked: (left, right, context) => trackComparison(openSnapshot(left), openSnapshot(right), context),
    },
    changed: (file, recorded, asked) => ({
      ...changed(file, recorded, asked),
      errors: file.blocks.length <= mostToNumber ? fitsNoMore(file, recorded, fonts, () => pagesOf(file)) : [],
    }),
    guarded,
    leftAsItWas: leftUnmarked,
    copy,
    snapshotFor,
    signedBy,
    changeFor,
  })
}
