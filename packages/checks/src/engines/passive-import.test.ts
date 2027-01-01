import programs from 'node:child_process'
import files from 'node:fs'
import { syncBuiltinESMExports } from 'node:module'
import net from 'node:net'
import threads from 'node:worker_threads'
import { isRefusal, type Refusal, type SessionHost } from '@office/core'
import { decks } from '@office/deck'
import { documents } from '@office/doc'
import { bytesOfText, checkPackage, OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { documentWith } from '../documents/tracked-document.ts'

const relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const address = 'http://127.0.0.1:0/'
const image = address + 'photo.png'
const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/'
const main = 'word/document.xml'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

function passive(run: (sessionHost: SessionHost) => void) {
  const attempts: string[] = [],
    restore: (() => void)[] = []
  let next = 0
  function attempt(name: string): never {
    attempts.push(name)
    throw new Error('Unexpected call ' + name)
  }
  const local: SessionHost = {
    context: () => ({
      now: '2026-12-21T09:00:00.000Z',
      author: 'local',
      ids: { next: () => 'local' + ++next },
      linked: () => attempt('linked'),
      upload: () => attempt('upload'),
    }),
  }
  function observe(target: object, name: string) {
    const previous = Object.getOwnPropertyDescriptor(target, name)
    if (previous === undefined) throw new Error('Missing runtime entry ' + name)
    function blocked(): never {
      return attempt(name)
    }
    Object.defineProperty(target, name, { value: blocked })
    restore.push(() => Object.defineProperty(target, name, previous))
    expect(Object.getOwnPropertyDescriptor(target, name)?.value).toBe(blocked)
  }
  try {
    for (const key of ['fetch', 'eval', 'WebSocket']) observe(globalThis, key)
    for (const key of ['spawn', 'spawnSync']) observe(programs, key)
    for (const key of ['connect', 'createConnection']) observe(net, key)
    for (const key of ['readFile', 'readFileSync', 'createReadStream']) observe(files, key)
    observe(threads, 'Worker')
    syncBuiltinESMExports()
    run(local)
    observe(globalThis, 'Function')
    run(local)
  } finally {
    for (const undo of restore.reverse()) undo()
    syncBuiltinESMExports()
  }
  expect(attempts).toEqual([])
}

function insert(pack: OfficePackage, part: string, before: string, content: string, type?: string) {
  const xml = pack.text(part)
  if (xml === undefined || !xml.includes(before)) throw new Error('Missing insertion point in ' + part)
  pack.setBytes(part, bytesOfText(xml.replace(before, content + before)), type)
}

function picture(pack: OfficePackage, part: string, tag: 'p' | 'pic') {
  const rel = pack.relate(part, relationships + '/image', image, true)
  const shape =
    '<a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
  const fill = `<a:blip r:link="${rel}"/><a:stretch><a:fillRect/></a:stretch>`
  const extra = tag === 'p' ? '<p:nvPr/>' : ''
  return `<${tag}:pic><${tag}:nvPicPr><${tag}:cNvPr id="50" name="Outside"/><${tag}:cNvPicPr/>${extra}</${tag}:nvPicPr><${tag}:blipFill>${fill}</${tag}:blipFill><${tag}:spPr>${shape}</${tag}:spPr></${tag}:pic>`
}

function checkPicture(bytes: Uint8Array, part: string) {
  const pack = OfficePackage.open(bytes)
  expect(checkPackage(pack)).toEqual([])
  const link = pack.relations(part).find((entry) => entry.target === image)
  expect(link).toMatchObject({ type: relationships + '/image', external: true })
  expect(pack.text(part)).toContain(`r:link="${link?.id}"`)
}

it('F06 leaves a DOCX picture link passive across a text edit [cap:WORK-K1]', () => {
  passive((local) => {
    const pack = OfficePackage.open(documentWith('<w:p><w:r><w:t>Draft</w:t></w:r></w:p>'))
    const graphic = `<a:graphic xmlns:a="${drawing}main"><a:graphicData uri="${drawing}picture" xmlns:pic="${drawing}picture">${picture(pack, main, 'pic')}</a:graphicData></a:graphic>`
    const inline = `<wp:inline xmlns:wp="${drawing}wordprocessingDrawing"><wp:extent cx="900000" cy="900000"/><wp:docPr id="1" name="Outside"/>${graphic}</wp:inline>`
    insert(pack, main, '<w:sectPr>', `<w:p><w:r><w:drawing>${inline}</w:drawing></w:r></w:p>`)
    const bytes = pack.save()
    checkPicture(bytes, main)
    const session = done(documents.importOffice(bytes, 'Brief.docx', local))
    try {
      expect(done(session.read()).text?.[0]).toMatchObject({ text: 'Draft' })
      done(session.edit([{ edit: 'setText', at: 'paragraph 1', text: 'Reviewed' }]))
      const saved = done(session.exportOffice()).bytes
      checkPicture(saved, main)
      const copy = done(documents.importOffice(saved, 'Edited.docx', local))
      try {
        expect(done(copy.read()).text?.[0]).toMatchObject({ text: 'Reviewed' })
      } finally {
        copy.dispose()
      }
    } finally {
      session.dispose()
    }
  })
})

it('F06 leaves a PPTX picture link passive across a transition edit [cap:WORK-K1]', () => {
  passive((local) => {
    const draft = decks.create('Show', local)
    const pack = (() => {
      try {
        done(draft.edit([{ edit: 'addSlide', layout: 'Title Only', title: 'Results', where: 'end' }]))
        return OfficePackage.open(done(draft.exportOffice()).bytes)
      } finally {
        draft.dispose()
      }
    })()
    const slide = pack
      .relations('ppt/presentation.xml')
      .find((entry) => entry.type === relationships + '/slide')?.target
    if (slide === undefined) throw new Error('Missing slide')
    insert(pack, slide, '</p:spTree>', picture(pack, slide, 'p'))
    const bytes = pack.save()
    checkPicture(bytes, slide)
    const session = done(decks.importOffice(bytes, 'Show.pptx', local))
    try {
      expect(JSON.stringify(done(session.read({ place: 'Slide 1' })).text)).toContain('Results')
      done(
        session.edit([
          { edit: 'setSlide', slide: 'Slide 1', advanceMs: 2500, transition: 'push', transitionSpeed: 'slow' },
        ]),
      )
      const saved = done(session.exportOffice()).bytes
      checkPicture(saved, slide)
      const copy = done(decks.importOffice(saved, 'Edited.pptx', local))
      try {
        expect(JSON.stringify(done(copy.read({ what: 'outline' })))).toContain('advance after 2500 ms, slow push')
      } finally {
        copy.dispose()
      }
    } finally {
      session.dispose()
    }
  })
})

const workbook = 'xl/workbook.xml',
  sheet = 'xl/worksheets/sheet1.xml',
  link = 'xl/externalLinks/externalLink1.xml'
const connections = 'xl/connections.xml',
  query = 'xl/queryTables/queryTable1.xml',
  macro = 'xl/vbaProject.bin'
const macroType = 'application/vnd.ms-office.vbaProject',
  workbookType = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml'
const sheetType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.'
const sheetNs = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const sentinel = () => Uint8Array.from([0, 1, 2, 3, 254])

function spreadsheet(local: SessionHost) {
  const draft = workbooks.create('Model', local)
  try {
    done(draft.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[2, 3, '=A1*B1', 123]] }]))
    const pack = OfficePackage.open(done(draft.exportOffice()).bytes)
    const target = pack.relate(link, relationships + '/externalLinkPath', address + 'prices.xlsx', true)
    pack.setBytes(
      link,
      bytesOfText(
        `<externalLink xmlns="${sheetNs}" xmlns:r="${relationships}"><externalBook r:id="${target}"><sheetNames><sheetName val="Sheet1"/></sheetNames></externalBook></externalLink>`,
      ),
      sheetType + 'externalLink+xml',
    )
    const id = pack.relate(workbook, relationships + '/externalLink', link)
    insert(
      pack,
      workbook,
      '<calcPr',
      `<externalReferences><externalReference r:id="${id}"/></externalReferences>`,
      workbookType,
    )
    insert(pack, sheet, '<v>123</v>', '<f>[1]Sheet1!A1</f>')
    pack.setBytes(
      connections,
      bytesOfText(
        `<connections xmlns="${sheetNs}"><connection id="1" name="Updates" type="4" refreshedVersion="6" refreshOnLoad="1"><webPr url="${address}updates"/></connection></connections>`,
      ),
      sheetType + 'connections+xml',
    )
    pack.relate(workbook, relationships + '/connections', connections)
    pack.setBytes(
      query,
      bytesOfText(`<queryTable xmlns="${sheetNs}" name="Reports" connectionId="1" refreshOnLoad="1"/>`),
      sheetType + 'queryTable+xml',
    )
    pack.relate(sheet, relationships + '/queryTable', query)
    pack.setBytes(macro, sentinel(), macroType)
    pack.relate(workbook, 'http://schemas.microsoft.com/office/2006/relationships/vbaProject', macro)
    return pack.save()
  } finally {
    draft.dispose()
  }
}

function checkWorkbook(bytes: Uint8Array) {
  const pack = OfficePackage.open(bytes)
  expect(checkPackage(pack)).toEqual([])
  expect(pack.contentType(workbook)).toBe(workbookType)
  expect(pack.contentType(macro)).toBe(macroType)
  expect(pack.bytes(macro)).toEqual(sentinel())
  const reference = pack.relations(workbook).find((entry) => entry.type === relationships + '/externalLink')
  expect(reference).toMatchObject({ target: link, external: false })
  expect(pack.text(workbook)).toContain(`<externalReference r:id="${reference?.id}"`)
  expect(pack.relations(workbook).find((entry) => entry.type === relationships + '/connections')?.target).toBe(
    connections,
  )
  expect(pack.relations(workbook).find((entry) => entry.type.endsWith('/vbaProject'))?.target).toBe(macro)
  expect(pack.relations(sheet).find((entry) => entry.type === relationships + '/queryTable')?.target).toBe(query)
  expect(pack.text(query)).toContain('connectionId="1"')
  expect(pack.text(connections)).toContain(`url="${address}updates"`)
  expect(pack.text(connections)).toContain('refreshOnLoad="1"')
  expect(pack.relations(link)).toMatchObject([
    { type: relationships + '/externalLinkPath', external: true, target: address + 'prices.xlsx' },
  ])
  expect(pack.text(sheet)).toContain('[1]Sheet1!A1')
}

it('F06 leaves XLSM workbook links, web queries and VBA parts passive [cap:WORK-K1]', () => {
  passive((local) => {
    const bytes = spreadsheet(local)
    checkWorkbook(bytes)
    const session = done(workbooks.importOffice(bytes, 'Model.xlsm', local))
    try {
      expect(done(session.sources()).outside).toEqual([{ name: 'prices.xlsx', state: 'cached' }])
      expect(done(done(session.range('Sheet1!D1')).read()).cells).toMatchObject([[{ value: 123 }]])
      const total = done(session.range('Sheet1!C1'))
      expect(done(total.read()).cells).toMatchObject([[{ value: 6 }]])
      done(done(session.range('Sheet1!A1')).set([[5]]))
      expect(done(total.read()).cells).toMatchObject([[{ value: 15 }]])
      const saved = done(session.exportOffice()).bytes
      checkWorkbook(saved)
      const copy = done(workbooks.importOffice(saved, 'Edited.xlsm', local))
      try {
        expect(done(copy.sources()).outside).toEqual([{ name: 'prices.xlsx', state: 'cached' }])
        expect(done(done(copy.range('Sheet1!D1')).read()).cells).toMatchObject([[{ value: 123 }]])
        expect(done(done(copy.range('Sheet1!C1')).read()).cells).toMatchObject([[{ value: 15 }]])
      } finally {
        copy.dispose()
      }
    } finally {
      session.dispose()
    }
  })
})
