import { Clock, Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { asUploaded, forTheAddIn, noSignatureHere, ofADraft, shortened, signatureEnded } from './download-notes.ts'
import { asItArrived, type Made } from './original-file.ts'
import { tooLargeToWrite } from './too-large.ts'
import { doubtOf, pageOf, type Inspection } from './download-warnings.ts'
import { mergeDownload } from './merge-exports.ts'
import { pdfExport, validJob } from './pdf-exports.ts'
import { actions, isRefusal, refuse, type Refusal } from '@office/core'
import { needs, notThere, rankOf } from '../access/roles.ts'
import type { About, Work } from '../artifacts/keeper.ts'
import { Shelf } from '../access/shelf.ts'
import { restOf } from '../access/still-stands.ts'
import { markedCopy } from '../artifacts/given-copies.ts'
import { shownPaper } from '../artifacts/link-states.ts'
import { notCurrentLinks } from '../artifacts/linked-numbers.ts'
import type { Copy } from '../artifacts/served-type.ts'
import { doubtsToConfirm, listOfDoubts, type Doubt } from '../artifacts/doubt-list.ts'
import { whyNotGiven } from '../artifacts/sound-file.ts'
import { asOfToday, tellHistory, zonedNow } from '../artifacts/save.ts'
import { artifact } from '../store/artifact.ts'
import { export_ } from '../store/export.ts'
import { freshId, freshKey, printOf } from '../store/together/transaction.ts'
import { addressesOf } from './locked-files.ts'
import { authorOf } from './edit.ts'
import { carry, type Call, type Carried } from './handler.ts'
import { branchOf, nameOfCopy } from './which-draft.ts'

type Input = typeof actions.download.input.Type
const mostNotes = 200,
  mostWarnings = 100_000
const documentCopies: ReadonlySet<Input['format']> = new Set(['doc', 'odt', 'rtf', 'html'])
function whyNotToRefresh(
  { who }: Call,
  { role, type }: About,
  { format, numbersOnly }: Input,
  isAsItIsNow: boolean,
): Refusal | undefined {
  if (who.kind !== 'web')
    return refuse(
      'not_allowed',
      'Only a person can ask for a copy to refresh, on our own page, because a number in it can be wrong without looking wrong. Take the Office file without "toRefresh"',
    )
  if (type.name !== 'spreadsheet' || format !== 'office' || numbersOnly || !isAsItIsNow)
    return refuse('invalid', 'Only the Excel file of a spreadsheet as it is now can be a copy to refresh')
  return needs(role, 'editor')
}
const make = Effect.fn('make')(function* (
  work: Work,
  about: About,
  input: Input,
  copy: Copy,
): Effect.fn.Return<Made | Refusal, Trouble> {
  if (input.pdfJob !== undefined) return yield* pdfExport(work, about, input.pdfJob)
  const { row, type, draft: its, role = 'viewer' } = about,
    { place, format } = input,
    revision = input.revision ?? its?.revision ?? row.revision,
    title = nameOfCopy(about)
  const isAsSigned = row.signature === 'holds' && its === undefined && format === 'office' && copy === 'full'
  if (format === 'original' || isAsSigned) {
    const { original: path = null, original_name: name = null } =
      (yield* work.tx.one(artifact.original, { id: row.id })) ?? {}
    if (path === null) return refuse('not_found', 'This file was not uploaded, so there is no original')
    if (type.name === 'pdf')
      return {
        bytes: yield* work.world.files.get(work.asking.organisation, path),
        type: 'application/octet-stream',
        name: name ?? title + '.' + type.name,
        notCurrent: [],
        links: [],
        revision: 0,
      }
    return yield* asItArrived(work, about, { path, name, title, isAsSigned, revision })
  }
  const gather = () =>
      Effect.gen(function* () {
        return { ...(yield* shownPaper(work, about, revision)), title }
      }),
    clock = () => zonedNow(work, row.workspace_id)
  if (format !== 'pdf' && format !== 'png' && format !== 'jpeg') {
    if (documentCopies.has(format) && row.type !== 'document')
      return refuse('invalid', 'Only a document can be downloaded as ' + format.toUpperCase())
    if ((format === 'xls' || format === 'xlsb') && row.type !== 'spreadsheet')
      return refuse('invalid', 'Only a workbook can be downloaded as ' + format.toUpperCase())
    if (format === 'ods' && row.type !== 'spreadsheet')
      return refuse('invalid', 'Only a workbook can be downloaded as ODS')
    if (format === 'tsv' && row.type !== 'spreadsheet')
      return refuse('invalid', 'Only a workbook can be downloaded as TSV')
    const written = yield* work.apart('write', copy, () =>
      Effect.gen(function* () {
        return {
          takes: { of: yield* gather(), how: { copy, format, place, delimited: input.delimited } },
          revision,
        }
      }),
    )
    if (isRefusal(written))
      return written.refused === 'too_large' && format === 'office' ? tooLargeToWrite(row.title) : written
    const no = yield* whyNotGiven(work, about, { copy, revision: written.revision, faults: written.made.faults })
    if (no !== undefined) return no
    const bytes =
      format !== 'office' || type.cameBack === undefined || its !== undefined
        ? written.made.bytes
        : yield* markedCopy(work, { artifact: row.id, revision: written.revision, copy }, written.made.bytes)
    const signature = format === 'office' && row.signature !== 'none'
    const notes = [
      ...(signature ? [row.signature === 'holds' ? noSignatureHere : signatureEnded] : []),
      ...(written.made.notes ?? []),
      ...(written.revision > 0 ? (written.made.onceEdited ?? []) : []),
    ]
    return {
      ...written.made,
      bytes,
      name: `${title}.${written.made.ending}`,
      revision: written.revision,
      ...(notes.length === 0 ? {} : { notes }),
    }
  }
  if (format === 'pdf') {
    const printed = yield* work.apart('pdf', role, () =>
      Effect.gen(function* () {
        return {
          takes: {
            of: yield* gather(),
            place,
            role,
            slides: input.slides,
            made: work.world.now(),
            now: yield* clock(),
          },
          revision,
        }
      }),
    )
    return isRefusal(printed)
      ? printed
      : {
          ...printed.made,
          type: 'application/pdf',
          name: `${title}.${format}`,
          notCurrent: [],
          revision: printed.revision,
        }
  }
  const image =
    format === 'jpeg' || input.slides !== undefined || input.width !== undefined
      ? { format, width: input.width }
      : undefined
  const drawn = yield* work.apart('picture', role, () =>
    Effect.gen(function* () {
      return {
        takes: { of: yield* gather(), place, index: 0, role, image, slides: input.slides, now: yield* clock() },
        revision,
      }
    }),
  )
  return isRefusal(drawn)
    ? drawn
    : {
        bytes: drawn.made.bytes,
        type: input.slides !== undefined ? 'application/zip' : format === 'jpeg' ? 'image/jpeg' : 'image/png',
        name: `${title}.${input.slides === undefined ? format : 'zip'}`,
        notExact: drawn.made.notExact,
        notCurrent: [],
        links: drawn.made.links,
        revision: drawn.revision,
      }
})
export const download = (inspections = new Shelf<Inspection>({ entries: 100, weight: mostWarnings })): Carried =>
  carry(actions.download, {
    run: (work, call, input: Input) =>
      Effect.gen(function* () {
        if (input.mergeJob !== undefined) return yield* mergeDownload(work, call, input, input.mergeJob)
        if (input.pdfJob !== undefined && !validJob(input, input.pdfJob))
          return refuse(
            'invalid',
            'Choose current PDF files, distinct output names and format pdf without other export options',
          )
        const branch = yield* branchOf(work, input)
        if (isRefusal(branch)) return branch
        if (branch !== 'main' && (input.revision !== undefined || input.format === 'original'))
          return refuse(
            'invalid',
            'A draft has no older version here. Leave out the revision, and take another format than "original"',
          )
        const opened = yield* input.pdfJob === undefined && input.revision === undefined && input.format !== 'original'
          ? asOfToday(work, input.id, branch, authorOf(call))
          : work.about(input.id)
        if (isRefusal(opened)) return opened
        const { role, row } = opened,
          older = (input.revision !== undefined && input.revision !== row.revision) || input.format === 'original',
          no = older || input.slides?.layout === 'notes' ? needs(role, 'editor') : undefined
        if (role === undefined || no !== undefined) return no ?? notThere()
        if (row.gone) return refuse('deleted', 'This file is in the bin')
        if (input.delimited !== undefined && (row.type !== 'spreadsheet' || !['csv', 'tsv'].includes(input.format)))
          return refuse('invalid', 'Choose text settings only for a worksheet CSV or TSV')
        if (input.slides !== undefined) {
          if (row.type !== 'deck' || input.place !== undefined || !['pdf', 'png', 'jpeg'].includes(input.format))
            return refuse('invalid', 'Use slides only for a deck PDF or images, without place')
          if (input.format !== 'pdf' && (input.slides.layout ?? 'slides') !== 'slides')
            return refuse('invalid', 'Handouts and notes require PDF')
        }
        if (input.width !== undefined && input.format !== 'png' && input.format !== 'jpeg')
          return refuse('invalid', 'Set a pixel width only for a PNG or JPEG')
        const notToRefresh = input.toRefresh
          ? whyNotToRefresh(call, opened, input, branch === 'main' && !older)
          : undefined
        if (notToRefresh !== undefined) return notToRefresh
        if (input.revision !== undefined && input.revision > row.revision)
          return refuse('invalid', `The file is at version ${row.revision}`)
        const scope = JSON.stringify([
          call.who.organisation_id,
          call.who.session_id,
          call.who.person_id,
          role,
          row.id,
          row.revision,
          branch,
          opened.draft?.revision,
          input.format,
          input.place,
          input.width,
          input.slides,
          input.delimited,
          input.numbersOnly,
          input.toRefresh,
          input.revision,
        ])
        if (input.after?.startsWith('review_') === true) {
          const [key = '', offset] = input.after.split(':'),
            entry = inspections.at(key, yield* Clock.currentTimeMillis),
            start = Number(offset)
          if (entry?.scope !== scope || !Number.isSafeInteger(start) || start < 0 || start >= entry.warnings.length)
            return refuse('changed_since', 'This review has expired or changed. Start the download again')
          return pageOf(key, entry, start, input.limit)
        }
        const copy: Copy = input.toRefresh
            ? 'refresh'
            : input.numbersOnly
              ? 'numbers'
              : rankOf(role) >= 3
                ? 'full'
                : 'clean',
          made = yield* make(work, opened, input, copy)
        if (isRefusal(made)) return made
        const linked = yield* notCurrentLinks(
            work,
            {
              id: row.id,
              draft: branch === 'main' ? undefined : branch,
              older: made.revision < (opened.draft?.revision ?? row.revision) ? made.revision : undefined,
            },
            made.links,
            authorOf(call),
          ),
          old: readonly Doubt[] = [...linked.moved, ...made.notCurrent.map(doubtOf)],
          { revision, notExact = [] } = made
        if (
          (input.format === 'ods' ||
            input.format === 'xls' ||
            input.format === 'xlsb' ||
            documentCopies.has(input.format)) &&
          (old.length > 0 || linked.notCheckable > 0)
        )
          return refuse(
            'unconfirmed',
            'Check and refresh linked values before converting to ' + input.format.toUpperCase(),
          )
        const delimited = input.format === 'csv' || input.format === 'tsv'
        if (delimited && old.length > 0) {
          const kind = input.format.toUpperCase()
          call.confirmations.ask({
            says: `Give out "${nameOfCopy(opened)}" as a ${kind}, in which ${old.length === 1 ? 'one number is' : `${old.length} numbers are`} not current. A ${kind} has no notes that could say so`,
            items: doubtsToConfirm(old),
            belongsTo: { id: row.id, branch, revision },
            rests: [restOf(opened)],
          })
          if (call.approved === undefined) return { body: {} }
        }
        if (copy === 'refresh') {
          const main = yield* work.file(row.id, 'main', 'save'),
            told = isRefusal(main)
              ? main
              : yield* tellHistory(
                  work,
                  main,
                  authorOf(call),
                  `Downloaded version ${revision} to refresh in Excel, and confirmed that numbers in that copy can be wrong on a computer without the add-in`,
                )
          if (isRefusal(told)) return told
        }
        const give = (
          bytes: Uint8Array,
          name: string,
          type: string,
        ): Effect.Effect<
          { readonly url: string; readonly expires: string; readonly protectUrl?: string } | undefined,
          Trouble
        > =>
          Effect.gen(function* () {
            const id = freshId('e'),
              key = freshKey('ek'),
              path = yield* work.world.files.put(work.asking.organisation, 'exports', bytes)
            const ends = yield* work.tx.one(export_.add, {
              id,
              artifact: row.id,
              draft: branch === 'main' ? null : branch,
              revision,
              format: input.format,
              copy,
              role: rankOf(role),
              name,
              type,
              path,
              size: bytes.length,
              print: printOf(key),
              sources: made.sources === undefined ? null : JSON.stringify(made.sources),
            })
            if (!ends) return undefined
            return { ...addressesOf(call.desk.origin, { id, key, name }), expires: ends.ends_at.toISOString() }
          })
        const from = Number(input.after ?? 0),
          needsList =
            old.length > 0 &&
            (delimited ||
              (input.format === 'office' &&
                row.type === 'spreadsheet' &&
                (linked.moved.length > 0 || made.notCurrent.some((n) => n.noted !== true))))
        const list = needsList
          ? {
              listUrl: (yield* give(
                listOfDoubts(old),
                `${nameOfCopy(opened)}, numbers that are not current.csv`,
                'text/csv; charset=utf-8',
              ))?.url,
            }
          : {}
        const instructions =
          copy === 'refresh'
            ? [forTheAddIn]
            : input.format === 'original'
              ? [asUploaded(opened.row.type)]
              : input.format === 'office' && branch !== 'main' && opened.type.cameBack !== undefined
                ? [ofADraft]
                : []
        const notes = shortened([...instructions, ...(made.notes ?? [])])
        const issued = yield* give(made.bytes, made.name, made.type)
        if (!issued) return refuse('changed_since', 'Read the current files before exporting')
        const body = {
          status: 'ready',
          ...(made.output === undefined ? {} : { pdfOutput: made.output }),
          ...issued,
          copy,
          revision,
          ...(branch === 'main' ? {} : { draft: branch }),
          ...(old.length === 0
            ? {}
            : { warningCount: old.length, confirmableCount: old.filter((n) => n.confirmable === true).length }),
          ...(linked.notCheckable === 0 ? {} : { notCheckable: linked.notCheckable }),
          ...list,
          ...(notExact.length === 0 ? {} : { notExact: notExact.slice(0, mostNotes) }),
          ...(notes.length === 0 ? {} : { notes }),
        }
        const entry = { scope, body, warnings: old }
        if (from + input.limit >= old.length) return pageOf('', entry, from, input.limit)
        const key = freshKey('review')
        if (old.length <= mostWarnings) {
          const { organisation } = work.asking,
            expires = Date.parse(issued.expires)
          inspections.keep(
            key,
            { organisation, expires, weight: old.length, value: entry },
            yield* Clock.currentTimeMillis,
          )
        } else
          return {
            body: { ...body, notCurrent: old.slice(from, from + input.limit), next: String(from + input.limit) },
          }
        return pageOf(key, entry, from, input.limit)
      }),
  })
