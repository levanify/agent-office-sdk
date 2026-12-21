import { fileKinds, type FileKind, isRefusal } from '@office/core'
import { bytesOfText, OfficePackage, textOfBytes } from '@office/ooxml'
import { joinedTypes, type Served } from '@office/server'
import { describe, expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'
import { keptBy, writtenAgain } from './single-edits.ts'
import type { Touching } from './single-edits.data.ts'

const day = { now: '2026-12-19T09:00:00', fresh: 'no' } as const
const main = { spreadsheet: 'xl/workbook.xml', deck: 'ppt/presentation.xml', document: 'word/document.xml' } as const,
  within = {
    spreadsheet: /^xl\/worksheets\/[^/]+\.xml$/,
    deck: /^ppt\/slides\/[^/]+\.xml$/,
    document: /^word\/document\.xml$/,
  } as const
const inside = (pack: OfficePackage, type: FileKind): string => pack.paths.find((p) => within[type].test(p)) ?? ''
const first = {
  spreadsheet: [
    {
      edit: 'setCells',
      at: 'Sheet1!A1',
      values: [
        ['Price', 12],
        ['Cost', '=B1*2'],
      ],
    },
  ],
  deck: [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Price here' }],
  document: [
    { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Price here' }, { paragraph: 'Cost there' }] },
  ],
} as const
const small = {
  spreadsheet: 'a typed cell',
  deck: 'the place of a shape',
  document: 'the words of a paragraph',
} as const satisfies Readonly<Record<string, Touching>>
const strange = '<ext uri="{0}"><q:note xmlns:q="urn:strange" a="1" b="2"><q:in>kept</q:in></q:note></ext>'
function uploaded(type: Served<FileKind>): Uint8Array {
  const file = type.open(type.empty('Tried'))
  let next = 0
  const done = file.request(
    first[type.name],
    {
      ids: { next: () => `made${++next}n` },
      author: 'u_1',
      authorName: 'Ann',
      now: '2026-12-19T09:00:00.000Z',
      upload: () => undefined,
      linked: () => undefined,
      source: () => undefined,
    },
    day,
  )
  if ('refusal' in done) throw new Error(done.refusal.message)
  const pack = OfficePackage.open(writtenAgain(type, file))
  pack.setBytes('custom/strange.bin', new Uint8Array([1, 2, 3, 4, 5]), 'application/x-strange')
  pack.relate(main[type.name], 'urn:strange/kept', 'custom/strange.bin')
  pack.setBytes(
    'custom/strange.xml',
    bytesOfText(`<s xmlns="urn:strange"><one a="1"/><two>text</two></s>`),
    'application/xml',
  )
  pack.relate(main[type.name], 'urn:strange/words', 'custom/strange.xml')
  const prefix = { spreadsheet: '', deck: 'p:', document: '' }[type.name],
    text = textOfBytes(pack.bytes(inside(pack, type.name)) ?? new Uint8Array())
  if (prefix !== '' || type.name === 'spreadsheet')
    pack.setBytes(
      inside(pack, type.name),
      bytesOfText(
        text.replace(
          /<\/(p:sld|worksheet)>$/,
          (_, root: string) =>
            `<${prefix}extLst>${strange.replace('<ext ', `<${prefix}ext `).replace('</ext>', `</${prefix}ext>`)}</${prefix}extLst></${root}>`,
        ),
      ),
    )
  return pack.save()
}
type Harm = (pack: OfficePackage, type: FileKind) => void
const replaced = (pack: OfficePackage, part: string, from: RegExp, to: string): void => {
  const text = textOfBytes(pack.bytes(part) ?? new Uint8Array())
  if (!from.test(text)) throw new Error(`Nothing to harm in ${part}`)
  pack.setBytes(part, bytesOfText(text.replace(from, to)))
}
const harming = (type: Served<FileKind>, harm: Harm): Served<FileKind> => ({
  ...type,
  open: (snapshot) => {
    const file = type.open(snapshot)
    return {
      ...file,
      writeOffice: (how) => {
        const made = file.writeOffice(how)
        if (isRefusal(made)) return made
        const pack = OfficePackage.open(made.bytes)
        harm(pack, type.name)
        return { ...made, bytes: pack.save() }
      },
    }
  },
})
const harms: readonly {
  readonly does: string
  readonly harm: Harm
  readonly found: RegExp
  readonly only?: readonly FileKind[]
}[] = [
  {
    does: 'one byte of a part nobody knows',
    harm: (pack) => {
      pack.setBytes('custom/strange.bin', new Uint8Array([1, 2, 9, 4, 5]))
    },
    found: /^custom\/strange\.bin {2}bytes$/m,
  },
  {
    does: 'one letter in a strange part',
    harm: (pack) => {
      replaced(pack, 'custom/strange.xml', /text/, 'test')
    },
    found: /^custom\/strange\.xml s\/two\S* text$/m,
  },
  {
    does: 'the type of a part',
    harm: (pack) => {
      pack.setBytes('custom/strange.bin', new Uint8Array([1, 2, 3, 4, 5]), 'application/x-other')
    },
    found: /^custom\/strange\.bin its type attribute ContentType$/m,
  },
  {
    does: 'where a link leads',
    harm: (pack, type) => {
      replaced(pack, main[type].replace(/([^/]*)$/, '_rels/$1.rels'), /strange\.bin/, 'strange.xml')
    },
    found: /Relationships\/kept gone$/m,
  },
  {
    does: 'a whole element',
    harm: (pack, type) => {
      replaced(pack, inside(pack, type), /<q:in>kept<\/q:in>/, '')
    },
    found: /note\S*\/in\S* gone$/m,
    only: ['spreadsheet', 'deck'],
  },
  {
    does: 'one attribute',
    harm: (pack, type) => {
      replaced(pack, inside(pack, type), / b="2"/, '')
    },
    found: /note\S* attribute b$/m,
    only: ['spreadsheet', 'deck'],
  },
  {
    does: 'a style',
    harm: (pack) => {
      replaced(pack, 'word/styles.xml', /<w:style [\s\S]*?<\/w:style>/, '')
    },
    found: /^word\/styles\.xml styles\/style\S* gone$/m,
    only: ['document'],
  },
]
const types = new Map((await joinedTypes(fontFolder)).map((t) => [t.name, t]))
const all = ['spreadsheet', 'deck', 'document'] as const
const its = (name: FileKind): Served<FileKind> => {
  const type = types.get(name)
  if (type === undefined) throw new Error(name)
  return type
}
const lost = (type: Served<FileKind>, bytes: Uint8Array, only: readonly Touching[]): string => {
  const kept = keptBy(type, bytes, 'Tried', only)
  if (typeof kept === 'string') throw new Error(kept)
  expect(kept).toHaveLength(only.length)
  return kept.flatMap((k) => k.lost.map((c) => `${c.part} ${c.element} ${c.what}`)).join('\n')
}

describe('what an edit may not touch', () => {
  it.each(all)(
    'F05 stays as it was in a %s, to the byte, whether one thing is edited or nothing',
    (name) => {
      expect(lost(its(name), uploaded(its(name)), ['nothing', small[name]])).toBe('')
    },
    60_000,
  )
  it.each(all.flatMap((name) => harms.filter((h) => h.only?.includes(name) ?? true).map((h) => ({ name, ...h }))))(
    'F05 is missed, with its part and its place, when a $name loses $does',
    ({ name, harm, found }) => {
      expect(lost(harming(its(name), harm), uploaded(its(name)), [small[name]])).toMatch(found)
    },
    60_000,
  )
})

it('F05 keeps package checks on every default Office reader when Boards are available [cap:WORK-K2]', () => {
  expect([...types.keys()]).toEqual(fileKinds)
  for (const kind of fileKinds) {
    const provider = its(kind)
    expect(provider.capabilities.office).toBe(true)
    const checks = keptBy(provider, uploaded(provider), 'Tried', ['nothing'])
    if (typeof checks === 'string') throw new Error(checks)
    expect(checks).toHaveLength(1)
    expect(checks[0]?.lost).toEqual([])
    expect(OfficePackage.open(checks[0]?.written ?? new Uint8Array()).paths).toContain(main[kind])
  }
})
