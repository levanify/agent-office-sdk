import { readdir, readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import * as core from '@office/core'
import * as deck from '@office/deck'
import * as deckEditor from '@office/deck/editor'
import * as doc from '@office/doc'
import * as docEditor from '@office/doc/editor'
import * as draw from '@office/draw'
import * as drawEditor from '@office/draw/editor'
import * as drawEditorEffect from '@office/draw/editor/effect'
import * as addins from '@office/office-addins'
import * as ooxml from '@office/ooxml'
import * as pdf from '@office/pdf'
import * as pdfEditor from '@office/pdf/editor'
import * as react from '@office/react'
import * as server from '@office/server'
import * as serverEffect from '@office/server/effect'
import * as sheet from '@office/sheet'
import * as sheetEditor from '@office/sheet/editor'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { turnedInto } from '@office/core'
import { routes } from '../access/door-cases.ts'

const root = fileURLToPath(new URL('../../../../', import.meta.url)),
  read = (path: string): Promise<string> => readFile(`${root}${path}`, 'utf8'),
  Manifest = Schema.Struct({ name: Schema.String, exports: Schema.Record(Schema.String, Schema.String) })

const modules: Readonly<Record<string, object>> = {
  '@office/core': core,
  '@office/deck': deck,
  '@office/deck/editor': deckEditor,
  '@office/doc': doc,
  '@office/doc/editor': docEditor,
  '@office/draw': draw,
  '@office/draw/editor': drawEditor,
  '@office/draw/editor/effect': drawEditorEffect,
  '@office/office-addins': addins,
  '@office/ooxml': ooxml,
  '@office/pdf': pdf,
  '@office/pdf/editor': pdfEditor,
  '@office/react': react,
  '@office/server': server,
  '@office/server/effect': serverEffect,
  '@office/sheet': sheet,
  '@office/sheet/editor': sheetEditor,
}
const isFunction = (value: unknown): boolean =>
  typeof value === 'function' && (!Schema.isSchema(value) || value.prototype instanceof Error)
const functions = (): readonly string[] =>
  Object.entries(modules).flatMap(([module, its]) =>
    Object.entries(its)
      .filter(([, value]) => isFunction(value))
      .map(([name]) => `${module} ${name}`),
  )
async function entries(): Promise<readonly string[]> {
  const folders = (await readdir(`${root}packages`)).filter((folder) => folder !== 'checks')
  const each = await Promise.all(
    folders.map(async (folder) =>
      Schema.decodeUnknownSync(Manifest)(JSON.parse(await read(`packages/${folder}/package.json`))),
    ),
  )
  return each.flatMap(({ name, exports }) =>
    Object.keys(exports)
      .filter((entry) => !entry.endsWith('.css'))
      .map((entry) => name + entry.slice(1)),
  )
}
async function panels(): Promise<readonly string[]> {
  const list = await read('packages/server/src/mcp/tool-list.ts')
  return [...list.matchAll(/name === '(\w+)' && view !== undefined/g)].map(([, name]) => String(name))
}
async function commands(): Promise<readonly string[]> {
  const image = await read('packaging/image.mjs'),
    inImage = /for \(const name of \[([^\]]+)\]/.exec(image)?.[1]?.match(/[a-z-]+/g) ?? [],
    texts = await Promise.all(inImage.map(async (name) => [name, await read(`app/src/server/${name}.ts`)] as const)),
    runs = texts.filter(([, text]) => /^(?:await \w+|command)\(/m.test(text)).map(([name]) => `server/${name}.js`),
    steps = [...(await read('app/src/server/move.ts')).matchAll(/what === '(\w+)'/g)].map(([, step]) => step),
    scripts = (await readdir(`${root}packaging/container`)).filter((name) => name.endsWith('.sh')),
    licence = /\[((?:'\w+'(?:, )?)+)\]\.includes\(what\)/.exec(await read('packaging/licence.mjs'))?.[1]?.match(/\w+/g)
  return [
    ...runs.filter((name) => name !== 'server/move.js'),
    ...steps.map((step) => `server/move.js ${step}`),
    ...scripts,
    ...(licence ?? []).map((step) => `packaging/licence.mjs ${step}`),
    'bun run start',
  ]
}

it('T13 lists every tool, address, function, command and panel that others use in catalogue.json, and nothing that is gone [cap:WORK-K2]', async () => {
  const listed = Schema.decodeUnknownSync(
    turnedInto(Schema.Record(Schema.String, Schema.Record(Schema.String, Schema.Array(Schema.String))), (kinds) =>
      Object.fromEntries(Object.entries(kinds).map(([kind, its]) => [kind, Object.keys(its).sort()])),
    ),
  )(JSON.parse(await read('catalogue.json')))
  expect(Object.keys(modules).sort()).toEqual((await entries()).toSorted())
  expect(listed).toEqual({
    tools: Object.keys(core.actions).sort(),
    endpoints: Object.keys(routes).sort(),
    functions: functions().toSorted(),
    commands: (await commands()).toSorted(),
    panels: await panels(),
  })
}, 60_000)
