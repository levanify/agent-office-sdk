import { actionClient, isRefusal } from '@office/core'
import { readDeck, shapesOn } from '@office/deck'
import { at, faultsOfFile, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { layoutHost } from './board-layout-host.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'

async function exercise(surface: 'sdk' | 'http' | 'mcp', via: Parameters<typeof layoutHost>[1]) {
  const host = await layoutHost(surface, via, [
    'importFlow',
    'importDiagram',
    'insertDiagram',
    'reconnectFrames',
    'renameFrame',
  ])
  try {
    const flow = { edit: 'importFlow', source: 'graph LR; A[Review] -->|check| B{Ready}; B --> C[Ship]', x: 0, y: 0 }
    const undoFlow = await host.apply(flow, { ...flow, source: 'graph LR; A --> A' }, 1)
    const idOf = async (label: string) =>
      z.string().parse((await host.inspect()).objects?.find((o) => o.text === label)?.id)
    const draft = await idOf('Review'),
      decision = await idOf('Ready'),
      check = await idOf('check')
    const object = async (id: string) => (await host.mediaAt(id)).objects?.[0]
    const edge = async (id: string, from: string, to: string) => {
      const item = (await object(id))?.edge
      return [item?.from.id === from, item?.to.id === to, item?.semantic ?? null]
    }
    host.record('importFlow graph', [true, true, null], await edge(check, draft, decision))
    host.record('importFlow decision', 'diamond', (await object(decision))?.frame?.style?.preset)
    host.record('importFlow private node', 'not_found', await host.outsideRead(draft))
    const cycle = await host.attempt(flow, { ...flow, source: 'flowchart LR; A --> B --> A' })
    host.record(
      'importFlow rejected batch',
      ['unsupported', 1],
      [isRefusal(cycle) ? cycle.refused : 'saved', (await host.inspect()).revision],
    )
    const model = { edit: 'importDiagram', source: 'erDiagram; COMPANY ||--o{ ACCOUNT : owns', x: 0, y: 160 }
    const uml = { ...model, source: 'classDiagram; Base <|-- Child; Child --> Product : supplies', y: 320 }
    const undoModel = await host.apply(model, { ...model, source: 'classDiagram' }, 2, uml)
    const company = await idOf('COMPANY'),
      account = await idOf('ACCOUNT'),
      owns = await idOf('owns'),
      base = await idOf('Base'),
      child = await idOf('Child'),
      product = await idOf('Product')
    const parent = z
      .string()
      .parse((await host.inspect()).objects?.find((o) => o.edge?.semantic?.kind === 'inheritance')?.id)
    const er = [true, true, { kind: 'er', from: 'one', to: 'zeroOrMany' }]
    host.record('importDiagram ER counts', er, await edge(owns, company, account))
    host.record('importDiagram inheritance', [true, true, { kind: 'inheritance' }], await edge(parent, child, base))
    host.record(
      'importDiagram association',
      [true, true, { kind: 'association' }],
      await edge(await idOf('supplies'), child, product),
    )
    host.record('importDiagram private edge', 'not_found', await host.outsideRead(owns))
    const sequence = {
      edit: 'insertDiagram',
      kind: 'sequence',
      x: 0,
      y: 480,
      participants: [
        { key: 'c', label: 'Client' },
        { key: 's', label: 'Service' },
      ],
      relations: [
        { kind: 'message', from: 'c', to: 's', label: 'Read' },
        { kind: 'message', from: 's', to: 'c', label: 'Result' },
      ],
    }
    const undoSeq = await host.apply(sequence, { ...sequence, kind: 'er' }, 3)
    const client = await idOf('Client'),
      service = await idOf('Service'),
      read = await idOf('Read'),
      reply = await idOf('Result')
    const returned = [true, true, { kind: 'message', order: 1 }]
    host.record('insertDiagram request', [true, true, { kind: 'message', order: 0 }], await edge(read, client, service))
    host.record('insertDiagram response', returned, await edge(reply, service, client))
    host.record(
      'insertDiagram message heights',
      [540, 576],
      [(await object(read))?.edge?.route?.label.y, (await object(reply))?.edge?.route?.label.y],
    )
    const wrong = await host.attempt(
      { edit: 'renameFrame', id: client, label: 'Bad' },
      { edit: 'reconnectFrames', id: read, from: { id: client, side: 'right' }, to: { id: company, side: 'left' } },
    )
    host.record(
      'insertDiagram mixed endpoints',
      ['invalid', 'Client'],
      [isRefusal(wrong) ? wrong.refused : 'saved', (await object(client))?.text],
    )
    const original = (await host.inspect()).objects
    await host.restart()
    expect((await host.inspect()).objects).toEqual(original)
    host.record('importFlow reopen', [true, true, null], await edge(check, draft, decision))
    host.record('importDiagram reopen', er, await edge(owns, company, account))
    host.record('insertDiagram reopen', returned, await edge(reply, service, client))
    const result = await host.exportMedia('board.pptx:1:' + client)
    expect(faultsOfFile(result.bytes)).toEqual([])
    const { deck } = readDeck(result.bytes, 'Export')
    const labels = deck.slides.flatMap((s) =>
      shapesOn(deck.tree(s.path))
        .filter((shape) => shape.kind === 'shape')
        .map((shape) => textOf(at(shape.element, 'p:txBody'))),
    )
    host.record(
      'insertDiagram PowerPoint omissions',
      [['Client'], true, true],
      [
        labels,
        result.warnings.some((m) => m.includes('lifelines')),
        result.warnings.some((m) => m.includes('connectors')),
      ],
    )
    await undoSeq()
    await undoModel()
    await undoFlow()
    return host.finish('BO15_OBSERVATIONS')
  } finally {
    await host.close()
  }
}
it('T13 A02 imports flows, UML and ER and creates sequences through the installed client [cap:BO-15] [cap:BO-16] [cap:BO-17] [cap:CMD-BOARD-IMPORT-FLOW] [cap:CMD-BOARD-INSERT-DIAGRAM] [cap:CMD-BOARD-IMPORT-DIAGRAM]', async () => {
  await withInstalledClient(async (connect) => expect(await exercise('sdk', () => connect)).toHaveLength(37))
}, 120000)
it('T16 A02 inspects and undoes flows, UML, ER and sequence graphs through HTTP and MCP after restart [cap:BO-15] [cap:BO-16] [cap:BO-17] [cap:CMD-BOARD-IMPORT-FLOW] [cap:CMD-BOARD-INSERT-DIAGRAM] [cap:CMD-BOARD-IMPORT-DIAGRAM]', async () => {
  const http = await exercise(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await exercise(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120000)
