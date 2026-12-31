import { Schema } from 'effect'
import { OpenArtifact, type RawEdit, type Role } from '@office/core'
import {
  BlockId,
  doc,
  openSnapshot,
  readDocument,
  saveSnapshot,
  snapshotFor,
  type Doc,
  type DocReader,
} from '@office/doc'
import { elementsOf, everyElement, textOf, type Element } from '@office/ooxml'
import { partsOf } from './everything-reached.ts'
import { contextFrom, did } from './sample-document.ts'
import { documentWith } from './tracked-document.ts'

export const hiddenWord = 'UNSEEN'
const textIn = (e: Element): string => [...everyElement(e)].map((x) => (x.name === 'w:t' ? textOf(x) : '')).join('')
const paragraphs = (doc: DocReader): readonly Element[] =>
  doc.stories.flatMap((s) => s.blocks).flatMap((b) => [...everyElement(b)].filter((e) => e.name === 'w:p'))
const words = (doc: DocReader): string =>
  paragraphs(doc)
    .map((p) => doc.inline(p).text)
    .join('\n')
const count = (text: string, of: string): number => text.split(of).length - 1

function wrongLinks(doc: DocReader): readonly string[] {
  const shown = new Map<string, string>(doc.margin.links.map((l) => [l.id, l.shown])),
    seen = new Set<string>()
  return doc.stories
    .flatMap((s) => [...everyElement(s.container)])
    .filter((e) => e.name === 'w:sdt')
    .flatMap((e) => {
      const tag =
        elementsOf(e)
          .filter((x) => x.name === 'w:sdtPr')
          .flatMap(elementsOf)
          .find((x) => x.name === 'w:tag')?.attributes['w:val'] ?? ''
      if (!tag.startsWith('office:l_')) return []
      const id = tag.slice(7),
        says = textIn(e),
        twice = seen.has(id)
      seen.add(id)
      return twice
        ? [`The linked number ${id} is there twice`]
        : shown.get(id) === says
          ? []
          : [`The linked number ${id} shows "${says}", and its record says "${shown.get(id) ?? 'nothing'}"`]
    })
}
function quoted(doc: DocReader, at: string): string | undefined {
  const [, id = '', from, to] = /^(k_\w+):(\d+)-(\d+):/.exec(at) ?? [],
    p = from === undefined || to === undefined ? undefined : doc.find(Schema.decodeUnknownSync(BlockId)(id))
  return p === undefined ? undefined : doc.inline(p).text.slice(Number(from), Number(to))
}
function lostWords(before: DocReader, after: DocReader): readonly string[] {
  const had = words(before),
    has = words(after)
  return before.margin.comments.flatMap((c) => {
    const said = quoted(before, c.at),
      now = after.margin.comments.find((x) => x.id === c.id)
    if (said === undefined || said === '' || now === undefined || count(has, said) < count(had, said)) return []
    const next = quoted(after, now.at) ?? (after.addressOf(now.at) === undefined ? '' : undefined)
    return next === undefined || next.includes(said) ? [] : [`The comment on "${said}" stands at "${next}" now`]
  })
}
const isDrawn = (doc: DocReader): boolean =>
  paragraphs(doc).some(
    (p) =>
      doc.inline(p).text.includes(hiddenWord) &&
      doc
        .inline(p)
        .pieces.some(
          (x) =>
            x.deleted === undefined &&
            x.text.includes(hiddenWord) &&
            (x.run === undefined || !doc.formatting.run(x.run, p).hidden),
        ),
  )
const writesAllAnew = ({ edit, at, part }: RawEdit): boolean =>
  edit === 'setTableCells' || (edit === 'setText' && part === undefined && typeof at === 'string' && !at.includes('"'))
export function notTrueAnyMore(before: DocReader, after: DocReader, step: RawEdit, told: string): string | undefined {
  const wrong = [...wrongLinks(after), ...(writesAllAnew(step) ? [] : lostWords(before, after))]
  if (wrong.length > 0) return wrong.join('\n')
  if (![words(after), told, JSON.stringify(after.margin.comments)].some((text) => text.includes(hiddenWord)))
    return undefined
  const seenBy = (role: Role): string => {
    const shown = openSnapshot(snapshotFor(after, role)),
      { comments, links, sources } = shown.margin
    return partsOf(shown) + JSON.stringify([comments, links, sources])
  }
  const reached = isDrawn(after) ? '' : seenBy('viewer') + seenBy('commenter') + told,
    at = reached.indexOf(hiddenWord)
  return at < 0 ? undefined : `A viewer gets hidden words: ${reached.slice(Math.max(0, at - 300), at + 100)}`
}

const run = (text: string, look = ''): string =>
    `<w:r>${look === '' ? '' : `<w:rPr>${look}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`,
  unseen = (text = ''): string => run(`${hiddenWord}${text}`, '<w:vanish/>'),
  p = (...inside: readonly string[]): string => `<w:p>${inside.join('')}</w:p>`
const ann = (id: number): string => `w:id="${id}" w:author="Ann" w:date="2026-11-03T09:00:00Z"`,
  cell = (inside: string): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${p(inside)}</w:tc>`
const body = [
  p(
    '<w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:bookmarkStart w:id="90" w:name="Deal"/>',
    run('Deal terms'),
    unseen(' price'),
    '<w:bookmarkEnd w:id="90"/>',
  ),
  p(run('Net debt of the group is USD million at the end of June. ')),
  p(
    run('Rate '),
    `<w:ins ${ann(1)}>${run('10')}</w:ins>`,
    `<w:del ${ann(2)}><w:r><w:delText>12</w:delText></w:r></w:del>`,
    run('% on '),
    `<w:fldSimple w:instr=" REF Deal ">${run('Deal terms')}</w:fldSimple>`,
    run(', page '),
    `<w:fldSimple w:instr=" PAGE ">${run('1')}</w:fldSimple>`,
  ),
  p(unseen(' note to the board')),
  p(run('Covenants hold with headroom.')),
  p(run('Leverage falls next year.')),
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell(run('Lender') + unseen())}${cell(run('Amount'))}</w:tr><w:tr>${cell(run('North Bank'))}${cell(run('USD'))}</w:tr></w:tbl>`,
  p(run('End')),
].join('')
export function markedDocument(): Uint8Array {
  const file = new OpenArtifact<DocReader, Doc>(doc, saveSnapshot(readDocument(documentWith(body), 'Marked').doc)),
    context = contextFrom('m'),
    number = (at: string, from: number, cell: string) => ({
      edit: 'linkTo',
      at,
      part: { from, to: from },
      artifact: 'a_1',
      address: `Model!${cell}`,
    })
  did(
    file,
    [number('paragraph 2', 25, 'C12'), number('table 1 B2', 3, 'C13'), number('paragraph 5', 0, 'C14')],
    context,
  )
  for (const at of [
    'paragraph 2 "USD"',
    'paragraph 2 "June"',
    'paragraph 3 "Rate"',
    'paragraph 5 "headroom"',
    'paragraph 6 "Leverage"',
    'paragraph 6 "next year"',
    'table 1 A2',
  ])
    did(file, [{ edit: 'addComment', at, text: 'Is this right?' }], context)
  did(
    file,
    [
      { edit: 'citeSource', at: 'paragraph 6 "falls"', web: 'https://example.com/plan' },
      { edit: 'citeSource', at: 'paragraph 4', web: `https://example.com/${hiddenWord}`, note: hiddenWord },
      { edit: 'addComment', at: 'paragraph 4', text: hiddenWord },
      { edit: 'addComment', at: `paragraph 1 "${hiddenWord} price"`, text: hiddenWord },
      { edit: 'addFootnote', at: 'paragraph 5 "Covenants"', text: 'Tested each quarter' },
    ],
    context,
  )
  return file.save()
}
