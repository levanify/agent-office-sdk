import { readDeck } from '@office/deck'
import { readDocument } from '@office/doc'
import { OfficePackage } from '@office/ooxml'
import { readWorkbook, valueAt } from '@office/sheet'
import { execFile } from 'node:child_process'
import { mkdtemp, readdir, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'

const program = fileURLToPath(new URL('../../run/invented-files.mjs', import.meta.url)),
  repository = fileURLToPath(new URL('../../../../', import.meta.url))
const Links = Schema.Array(
  Schema.Struct({
    file: Schema.String,
    at: Schema.String,
    address: Schema.String,
    shown: Schema.Array(Schema.Array(Schema.String)),
    says: Schema.Unknown,
  }),
)
const run = (
  flags: readonly string[],
  given: readonly string[],
): Promise<{ readonly code: number; readonly said: string }> =>
  new Promise((go) => {
    const child = execFile(process.execPath, [...flags, program, ...given], (_error, said, also) => {
      go({ code: child.exitCode ?? -1, said: said + also })
    })
  })
const textOf = (bytes: Uint8Array): string => {
  const file = OfficePackage.open(bytes)
  return file.paths
    .filter((path) => /^\/?(?:word\/document|ppt\/slides\/slide-?\d+)\.xml$/.test(path))
    .map((path) => file.text(path))
    .join('\n')
}

describe('files of invented companies', () => {
  let into = ''
  beforeAll(async () => {
    into = await mkdtemp(join(tmpdir(), 'invented-'))
  })
  afterAll(async () => {
    await rm(into, { recursive: true, force: true })
  })

  it('M01 makes ten sets whose deck and report show the numbers that the model comes to, and as many small files as asked', async () => {
    const { code, said } = await run([], ['--into', into, '--small', '12'])
    expect([code, said]).toEqual([0, expect.stringContaining('10 linked sets and 12 small files')])
    const sets = await readdir(join(into, 'linked')),
      small = await readdir(join(into, 'small', '000'))
    expect([sets.length, small.length]).toEqual([10, 12])
    for (const set of sets) {
      const read = (name: string): Promise<Uint8Array> => readFile(join(into, 'linked', set, name)),
        links = Schema.decodeUnknownSync(Links)(JSON.parse(new TextDecoder().decode(await read('links.json'))))
      const { book } = readWorkbook(await read('model.xlsx'), { title: 'Model', zone: 'UTC' }),
        deck = await read('for the board.pptx'),
        report = await read('report.docx'),
        texts: Readonly<Record<string, string>> = { 'for the board': textOf(deck), report: textOf(report) }
      expect([
        readDeck(deck, 'Deck').deck.slides.length,
        readDocument(report, 'Report').doc.title,
        links.length > 12,
      ]).toEqual([3, 'Report', true])
      for (const { file, address, shown, says } of links) {
        expect(valueAt(book, address)?.shown, `${set}, ${address}`).toEqual(shown)
        const [number, written] = [shown.flat()[0], says].map(
          (text) => /\d[\d,.]*/.exec(typeof text === 'string' ? text : '')?.[0] ?? 'no number',
        )
        if (shown.flat().length === 1 && !address.startsWith('Model!A')) {
          expect(texts[file], `${set}, ${file}, ${address}`).toContain(written)
          expect(
            Math.abs(Number(written?.replaceAll(',', '')) - Number(number?.replaceAll(',', ''))),
            `${set}, ${file}, ${address}`,
          ).toBeLessThanOrEqual(0.5)
        }
      }
    }
  }, 600_000)
  it('M01 makes nothing when it could read the licensed models, and nothing inside the repository', async () => {
    const open = await run(
        ['--permission', '--allow-fs-read=*', `--allow-fs-write=${into}/*`],
        ['--into', join(into, 'open'), '--small', '1'],
      ),
      here = await run([], ['--into', join(repository, 'packages/checks/invented'), '--small', '1'])
    expect([open.code, open.said]).toEqual([1, expect.stringContaining('may read the licensed models')])
    expect([here.code, here.said]).toEqual([1, expect.stringContaining('outside the repository')])
  }, 120_000)
})
