import { Result, Schema } from 'effect'
import { readAs, isRefusal } from '@office/core'
import { Literal, RunId, width, type SourceRun } from '../model/imported-run.ts'
import { transform } from '../model/page-space.ts'
import { metrics } from './letters.ts'
import { latin, reference, type ObjectBody, type Resolve } from './objects.ts'
import type { Sheet } from './page-tree.ts'
import type { TextPages } from './text-boxes.ts'

export interface Run extends SourceRun {
  readonly number: number
  readonly prefix: string
  readonly lengths: readonly number[]
}

function readRun(sheet: Sheet, resolve: Resolve, page: number, stream: string, body: string): Run | undefined {
  const header = /^BT (\/[\w.-]+) (\d{1,4}) Tf (-?\d{1,6}) (-?\d{1,6}) Td /.exec(body)
  if (header === null || header[1] === undefined) return undefined
  const size = Number(header[2]),
    face = metrics(sheet, resolve, header[1])
  if (isRefusal(face) || size === 0 || face.font.get('/Type') !== '/Font') return undefined
  const name = face.font.get('/BaseFont')
  if ((name !== '/Courier' && name !== '/Helvetica') || face.descriptor.get('/FontName') !== name) return undefined
  const flags = face.descriptor.get('/Flags'),
    symbolic = 4,
    nonsymbolic = 32
  if (
    flags !== undefined &&
    (typeof flags !== 'number' ||
      !Number.isInteger(flags) ||
      flags < 0 ||
      flags > 0xffffffff ||
      (flags & (symbolic | nonsymbolic)) !== nonsymbolic)
  )
    return undefined
  if (['/FontFile', '/FontFile2', '/FontFile3', '/CharSet'].some((key) => face.descriptor.has(key))) return undefined
  const widths = new Map<number, number>()
  for (const [index, advance] of face.widths.entries()) {
    if (typeof advance === 'number' && Number.isInteger(advance) && advance > 0 && advance <= 10000)
      widths.set(face.first + index, advance)
  }
  const lengths: number[] = [],
    part = /\(((?:[^()\\]|\\[()\\])*)\) Tj /y
  let text = '',
    at = header[0].length
  while (at < body.length - 2) {
    part.lastIndex = at
    const raw = part.exec(body)?.[1]
    if (raw === undefined || lengths.length >= 256) return undefined
    const value = raw.replaceAll(/\\([()\\])/g, '$1')
    lengths.push(value.length)
    text += value
    at = part.lastIndex
  }
  const parsed = readAs(Literal, text)
  if (Result.isFailure(parsed) || body.slice(at) !== 'ET') return undefined
  const runId = Schema.decodeUnknownSync(RunId)('r_' + stream.replace(' ', 'g').replace(' ', ''))
  const geometry = {
    matrix: transform(sheet, 1, 0, 0),
    unit: sheet.unit,
    x: Number(header[3]),
    y: Number(header[4]),
    ascent: face.ascent,
    descent: face.descent,
  }
  const run = {
    ...geometry,
    runId,
    number: Number.parseInt(stream, 10),
    prefix: header[0],
    lengths,
    widths,
    page,
    size,
    text: parsed.success,
    font: name.slice(1),
  }
  const units = width(run, text)
  if (
    units === undefined ||
    run.x < sheet.left ||
    run.x + (units * size) / 1000 > sheet.right ||
    run.y + (run.ascent * size) / 1000 > sheet.top ||
    run.y + (run.descent * size) / 1000 < sheet.bottom
  )
    return undefined
  return run
}

export function importedRuns(
  pages: readonly Sheet[],
  resolve: Resolve,
  managed: TextPages,
  references: ReadonlyMap<string, number>,
) {
  const runs = new Map<RunId, Run>()
  let budget = 4 * 1024 * 1024,
    glyphs = 100000
  for (const [index, page] of pages.entries()) {
    const target = managed.targets[index],
      stream = reference(page.contents)
    if (
      target === undefined ||
      managed.stories.has(target) ||
      page.groups.size !== 0 ||
      stream === undefined ||
      references.get(stream) !== 1
    )
      continue
    const object = resolve(stream)
    if (isRefusal(object) || object.stream === undefined || object.fields.size !== 1 || object.stream.length > 16384)
      continue
    budget -= object.stream.length
    if (budget < 0) break
    const run = readRun(page, resolve, index + 1, stream, latin(object.stream))
    if (run === undefined) continue
    glyphs -= run.text.length
    if (glyphs < 0) break
    runs.set(run.runId, run)
  }
  return { runs, limited: budget < 0 || glyphs < 0 }
}

export function replaceStreams(
  bodies: readonly ObjectBody[],
  runs: ReadonlyMap<RunId, Run>,
  changes: ReadonlyMap<RunId, Literal>,
): readonly ObjectBody[] {
  if (changes.size === 0) return bodies
  const updated = [...bodies]
  for (const [id, text] of changes) {
    const run = runs.get(id)
    if (run === undefined) throw new Error('Missing checked PDF text run')
    let body = run.prefix,
      at = 0
    for (const length of run.lengths) {
      body += '(' + text.slice(at, at + length).replaceAll(/[()\\]/g, '\\$&') + ') Tj '
      at += length
    }
    body += 'ET'
    const object =
      String(run.number) + ' 0 obj\n<< /Length ' + body.length + ' >>\nstream\n' + body + '\nendstream\nendobj'
    updated[run.number - 1] = Uint8Array.from(object, (char) => char.charCodeAt(0))
  }
  return updated
}
