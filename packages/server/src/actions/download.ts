import { doubtOf, pageOf, type Inspection } from './download-warnings.ts'
import { mergeDownload } from './merge-exports.ts'
import { pdfExport, validJob } from './pdf-exports.ts'
import type { PdfInputs, PdfFiles } from '../artifacts/pdf-files.ts'
import type { z } from 'zod'
import { actions, isRefusal, refuse, type Refusal } from '@office/core'
import { needs, notThere, rankOf } from '../access/roles.ts'
import type { About, Work } from '../artifacts/keeper.ts'
import { Shelf } from '../access/shelf.ts'
import { restOf } from '../access/still-stands.ts'
import { markedCopy } from '../artifacts/given-copies.ts'
import { shownPaper } from '../artifacts/link-states.ts'
import { paperOf } from '../artifacts/paper.ts'
import { notCurrentLinks } from '../artifacts/linked-numbers.ts'
import type { Copy, NotCurrent, PlacedLink } from '../artifacts/served-type.ts'
import { doubtsToConfirm, listOfDoubts, type Doubt } from '../artifacts/doubt-list.ts'
import { whyNotGiven } from '../artifacts/sound-file.ts'
import { asOfToday, tellHistory } from '../artifacts/save.ts'
import { artifact } from '../store/artifact.ts'
import { export_ } from '../store/export.ts'
import { freshId, freshKey, printOf } from '../store/together/transaction.ts'
import { authorOf } from './edit.ts'
import { carry, type Call, type Carried } from './handler.ts'
import { branchOf, nameOfCopy } from './which-draft.ts'

type Input = z.output<typeof actions.download.input>
interface Made {
  readonly notes?: readonly string[]
  readonly sources?: PdfInputs['sources']
  readonly output?: PdfFiles['output']
  readonly bytes: Uint8Array
  readonly type: string
  readonly name: string
  readonly notCurrent: readonly NotCurrent[]
  readonly links: readonly PlacedLink[]
  readonly revision: number
  readonly notExact?: readonly string[]
}
const noSignatureHere = 'The file is digitally signed, but this copy is not',
  signatureEnded = 'The digital signature that this file came with has ended. This copy is not signed'
const ofADraft =
  'This is a copy of a draft. If somebody changes it and uploads it, it becomes a new file, and no change of this one. To go on in Office, merge the draft first, and then download the file'
const notChecked =
  'We could not check whether the results in this file are current, because it is too large or this server is too busy'
const asUploaded =
  'This is the file as it was uploaded, without what was changed here since. Excel and other programs show its results as they were saved'
const forTheAddIn =
  'This copy keeps all formulas. Refresh it in Excel with the add-in. On a computer without the add-in, a number in it can be wrong without looking wrong'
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
const goesOutUnchecked: ReadonlySet<Refusal['refused']> = new Set(['too_large', 'took_too_long', 'again'])
const endingOf = (name: string | null): string | undefined => /\.([a-z]+)$/i.exec(name ?? '')?.[1]?.toLowerCase()
async function make(work: Work, about: About, input: Input, copy: Copy): Promise<Made | Refusal> {
  if (input.pdfJob !== undefined) return pdfExport(work, about, input.pdfJob)
  const { row, type, draft: its, role = 'viewer' } = about,
    { place, format } = input,
    revision = input.revision ?? its?.revision ?? row.revision,
    title = nameOfCopy(about)
  const isAsSigned = row.signature === 'holds' && its === undefined && format === 'office' && copy === 'full'
  if (format === 'original' || isAsSigned) {
    const { original: path = null, original_name: name = null } =
      (await work.tx.one(artifact.original, { id: row.id })) ?? {}
    if (path === null) return refuse('not_found', 'This file was not uploaded, so there is no original')
    if (type.name === 'records' || type.name === 'pdf')
      return {
        bytes: await work.world.files.get(work.asking.organisation, path),
        type: 'application/octet-stream',
        name: name ?? title + '.' + type.name,
        notCurrent: [],
        links: [],
        revision: 0,
      }
    const arrived = await work.apart('write', 'original', async () => ({
      takes: {
        of: { ...(await paperOf(work, about, 0)), title },
        how: { copy: 'full', format: 'office', place: undefined },
      },
      revision: 0,
    }))
    if (isRefusal(arrived) && !goesOutUnchecked.has(arrived.refused)) return arrived
    const checked = isRefusal(arrived) ? undefined : arrived.made
    const bytes = await work.world.files.get(work.asking.organisation, path),
      signatures =
        row.signature === 'none'
          ? undefined
          : await work.apart('signatures', row.id, () => Promise.resolve({ takes: { bytes }, revision: 0 }))
    if (isRefusal(signatures)) return signatures
    return {
      bytes,
      notes: [...(checked === undefined ? [notChecked] : []), ...(signatures?.made ?? [])],
      type: 'application/octet-stream',
      name: isAsSigned ? `${title}.${checked?.ending ?? endingOf(name) ?? type.endings[0] ?? 'bin'}` : (name ?? `${row.title}.${type.endings[0] ?? 'bin'}`),
      notCurrent: (checked?.notCurrent ?? []).map(({ place: at, state, lastKnown }) => ({
        place: at,
        state,
        ...(lastKnown === undefined ? {} : { lastKnown }),
      })),
      links: [],
      revision,
    }
  }
  const gather = async () => ({ ...(await shownPaper(work, about, revision)), title })
  if (format === 'records') {
    if (type.name !== 'records' || place !== undefined || input.numbersOnly)
      return refuse('invalid', 'Download a whole contact base without place or numbersOnly')
    const sent = await work.apart('send', role, async () => ({ takes: { of: await gather(), role }, revision }))
    if (isRefusal(sent)) return sent
    return {
      bytes: sent.made,
      name: title + '.records',
      type: 'application/json',
      links: [],
      notCurrent: [],
      revision: sent.revision,
    }
  }
  if (format !== 'pdf' && format !== 'png' && format !== 'jpeg') {
    if (documentCopies.has(format) && row.type !== 'document')
      return refuse('invalid', 'Only a document can be downloaded as ' + format.toUpperCase())
    if ((format === 'xls' || format === 'xlsb') && row.type !== 'spreadsheet')
      return refuse('invalid', 'Only a workbook can be downloaded as ' + format.toUpperCase())
    if (format === 'ods' && row.type !== 'spreadsheet')
      return refuse('invalid', 'Only a workbook can be downloaded as ODS')
    if (format === 'tsv' && row.type !== 'spreadsheet')
      return refuse('invalid', 'Only a workbook can be downloaded as TSV')
    const written = await work.apart('write', copy, async () => ({
      takes: { of: await gather(), how: { copy, format, place, delimited: input.delimited } },
      revision,
    }))
    if (isRefusal(written)) return written
    const no = await whyNotGiven(work, about, { copy, revision: written.revision, faults: written.made.faults })
    if (no !== undefined) return no
    const bytes =
      format !== 'office' || type.cameBack === undefined || its !== undefined
        ? written.made.bytes
        : await markedCopy(work, { artifact: row.id, revision: written.revision, copy }, written.made.bytes)
    return {
      ...written.made,
      bytes,
      name: `${title}.${written.made.ending}`,
      revision: written.revision,
      ...(format === 'office' && row.signature !== 'none'
        ? { notes: [row.signature === 'holds' ? noSignatureHere : signatureEnded] }
        : {}),
    }
  }
  if (format === 'pdf') {
    const printed = await work.apart('pdf', role, async () => ({
      takes: { of: await gather(), place, role, slides: input.slides },
      revision,
    }))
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
  const drawn = await work.apart('picture', role, async () => ({
    takes: { of: await gather(), place, index: 0, role, image, slides: input.slides },
    revision,
  }))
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
}
export const download = (inspections = new Shelf<Inspection>({ entries: 100, weight: mostWarnings })): Carried =>
  carry(actions.download, {
    run: async (work, call, input: Input) => {
      if (input.mergeJob !== undefined) return mergeDownload(work, call, input, input.mergeJob)
      if (input.pdfJob !== undefined && !validJob(input, input.pdfJob))
        return refuse(
          'invalid',
          'Choose current PDF files, distinct output names and format pdf without other export options',
        )
      const branch = await branchOf(work, input)
      if (isRefusal(branch)) return branch
      if (branch !== 'main' && (input.revision !== undefined || input.format === 'original'))
        return refuse(
          'invalid',
          'A draft has no older version here. Leave out the revision, and take another format than "original"',
        )
      const opened = await (input.pdfJob === undefined && input.revision === undefined && input.format !== 'original'
        ? asOfToday(work, input.id, branch, authorOf(call))
        : work.about(input.id))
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
          entry = inspections.at(key, Date.now()),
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
        made = await make(work, opened, input, copy)
      if (isRefusal(made)) return made
      const linked = await notCurrentLinks(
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
        const main = work.file(row.id, 'main', 'save'),
          told = isRefusal(main)
            ? main
            : await tellHistory(
                work,
                main,
                authorOf(call),
                `Downloaded version ${revision} to refresh in Excel, and confirmed that numbers in that copy can be wrong on a computer without the add-in`,
              )
        if (isRefusal(told)) return told
      }
      const give = async (
        bytes: Uint8Array,
        name: string,
        type: string,
      ): Promise<{ readonly url: string; readonly expires: string } | undefined> => {
        const id = freshId('e'),
          key = freshKey('ek'),
          path = await work.world.files.put(work.asking.organisation, 'exports', bytes)
        const ends = await work.tx.one(export_.add, {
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
        return { url: `${call.desk.origin}/v1/downloads/${id}?key=${key}`, expires: ends.ends_at.toISOString() }
      }
      const from = Number(input.after ?? 0),
        needsList =
          old.length > 0 &&
          (delimited ||
            (input.format === 'office' &&
              row.type === 'spreadsheet' &&
              (linked.moved.length > 0 || made.notCurrent.some((n) => n.noted !== true))))
      const list = needsList
        ? {
            listUrl: (
              await give(
                listOfDoubts(old),
                `${nameOfCopy(opened)}, numbers that are not current.csv`,
                'text/csv; charset=utf-8',
              )
            )?.url,
          }
        : {}
      const instructions =
        copy === 'refresh'
          ? [forTheAddIn]
          : input.format === 'original'
            ? [asUploaded]
            : input.format === 'office' && branch !== 'main' && opened.type.cameBack !== undefined
              ? [ofADraft]
              : []
      const notes = [...instructions, ...(made.notes ?? [])]
      const issued = await give(made.bytes, made.name, made.type)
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
        inspections.keep(key, { organisation, expires, weight: old.length, value: entry }, Date.now())
      } else
        return { body: { ...body, notCurrent: old.slice(from, from + input.limit), next: String(from + input.limit) } }
      return pageOf(key, entry, from, input.limit)
    },
  })
