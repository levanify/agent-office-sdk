import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { loadFonts, type Instruction } from '@office/draw'
import { at, attribute, childrenOf, checkPackage, everyElement, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'
import { TryDeck } from '../decks/try-deck.ts'
import { bothOrders } from '../decks/two-authors.ts'

const place = 'Slide 1/Team'
const node = (id: number, parent: number | null, text: string) => ({ id, parent, text })
const nodes = [node(1, null, 'Board'), node(2, 1, 'West'), node(3, 2, 'Retail'), node(4, 1, 'East')]
const position = { x: 10, y: 30, width: 640, height: 360 }
const create = {
  edit: 'setDiagram' as const,
  action: 'create' as const,
  slide: 'Slide 1',
  name: 'Team',
  layout: 'down' as const,
  position,
  nodes,
}
const select = { edit: 'setDiagram', diagram: place } as const
const move = { ...select, action: 'move' as const, id: 4, parent: 3, index: 0 }
const promote = { ...select, action: 'promote' as const, id: 3 }
const rename = { ...select, action: 'rename' as const, id: 3, text: 'Sales' }
const layout = { ...select, action: 'layout' as const, layout: 'right' as const }
const blank = { edit: 'addSlide', where: 'end', layout: 'Blank' } as const
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
function setup() {
  const host = new TryDeck()
  const show = decks.create('Team map', { context: host.context })
  done(show.edit([blank]))
  return { show, host }
}
type Show = ReturnType<typeof decks.open>
const inspect = (show: Show, where = place) => done(show.read({ what: 'object', place: where })).objects?.[0]
function native(show: Show) {
  const pack = OfficePackage.open(done(show.exportOffice()).bytes)
  expect(checkPackage(pack)).toEqual([])
  const tree = (kind: string) => {
    const path = pack.paths.find((name) => name.startsWith('ppt/diagrams/' + kind) && name.endsWith('.xml'))
    const result = pack.xml(path ?? '')
    if (!result) throw new Error('Missing ' + kind)
    return result
  }
  const data = tree('data'),
    drawing = tree('drawing')
  const frames = [...everyElement(drawing)].filter(
    (item) => item.name === 'dsp:sp' && at(item, 'dsp:txBody') !== undefined,
  )
  const points = childrenOf(at(data, 'dgm:ptLst'), 'dgm:pt').filter(
    (item) => (attribute(item, 'type') ?? 'node') === 'node',
  )
  const edges = childrenOf(at(data, 'dgm:cxnLst'), 'dgm:cxn')
  const associations = edges
    .filter((item) => attribute(item, 'type') === 'presOf')
    .map((item) => attribute(item, 'destId'))
  expect(frames).toHaveLength(points.length)
  for (const frame of frames) expect(associations).toContain(attribute(frame, 'modelId'))
  const rel = attribute(at(data, 'dgm:extLst', 'a:ext', 'dsp:dataModelExt'), 'relId')
  const relations = pack.paths.find((name) => name.startsWith('ppt/slides/_rels/') && name.endsWith('.rels'))
  const bindings = childrenOf(pack.xml(relations ?? ''), 'Relationship')
  const draw = bindings.find((item) => attribute(item, 'Id') === rel)
  expect(attribute(draw, 'Type')).toMatch(/\/diagramDrawing$/)
  for (const kind of ['diagramData', 'diagramLayout', 'diagramQuickStyle', 'diagramColors'])
    expect(bindings.some((item) => attribute(item, 'Type')?.endsWith('/' + kind))).toBe(true)
  const locations = frames.map((item) => at(item, 'dsp:spPr', 'a:xfrm', 'a:off')?.attributes)
  return {
    pack,
    locations,
    points,
    layout: attribute(tree('layout'), 'uniqueId'),
    edges: edges
      .filter((item) => (attribute(item, 'type') ?? 'parOf') === 'parOf')
      .map((item) => [attribute(item, 'srcId'), attribute(item, 'destId')]),
  }
}
function glyphs(steps: readonly Instruction[]): string {
  return steps
    .map((step) =>
      step.kind === 'group' || step.kind === 'clip' ? glyphs(step.inside) : step.kind === 'glyphs' ? step.text : '',
    )
    .join('')
}
it('D04 D08 promotes, reparents and relabels a native diagram before switching its layout and reopening [cap:SL-26]', async () => {
  const { show, host } = setup()
  try {
    expect(show.edit([create])).not.toHaveProperty('refused')
    expect(inspect(show)).toMatchObject({ diagram: { layout: 'down', nodes } })
    const before = native(show)
    expect(before.points).toHaveLength(4)
    expect(before.edges).toContainEqual(['2', '3'])
    done(show.edit([promote, move, rename]))
    const expected = [node(1, null, 'Board'), node(2, 1, 'West'), node(3, 1, 'Sales'), node(4, 3, 'East')]
    expect(done(show.read({ what: 'content', place })).text).toMatchObject([{ diagram: { nodes: expected } }])
    const down = native(show)
    expect(down.edges).toContainEqual(['3', '4'])
    expect(down.edges).toContainEqual(['1', '3'])
    expect(down.edges).not.toContainEqual(['2', '3'])
    done(show.edit([layout]))
    const right = native(show)
    expect(right.layout).not.toBe(down.layout)
    expect(right.locations).not.toEqual(down.locations)
    expect(right.edges).toEqual(down.edges)
    const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
    const words = glyphs(done(show.pages(fonts)).page(0)?.instructions ?? [])
    for (const item of expected) expect(words).toContain(item.text)
    expect(words).not.toContain('Retail')
    done(show.undo())
    expect(inspect(show)).toMatchObject({ diagram: { layout: 'down', nodes: expected } })
    done(show.redo())
    for (const copy of [
      decks.open(done(show.save()), { context: host.context }),
      done(decks.importOffice(right.pack.save(), 'Team.pptx', { context: host.context })),
    ]) {
      try {
        expect(inspect(copy)).toMatchObject({ diagram: { layout: 'right', nodes: expected } })
        done(
          copy.edit([
            { ...select, action: 'demote', id: 3 },
            { ...select, action: 'add', item: node(5, 2, 'Legal'), index: 0 },
          ]),
        )
        expect(inspect(copy)).toMatchObject({
          diagram: { nodes: [expected[0], expected[1], node(5, 2, 'Legal'), node(3, 2, 'Sales'), expected[3]] },
        })
        done(copy.edit([{ ...select, action: 'remove', id: 3 }]))
        expect(inspect(copy)).toMatchObject({ diagram: { nodes: [expected[0], expected[1], node(5, 2, 'Legal')] } })
        expect(native(copy).points).toHaveLength(3)
      } finally {
        copy.dispose()
      }
    }
  } finally {
    show.dispose()
  }
})
it('D08 rejects duplicate nodes, missing parents, cycles, invalid promotions and overlapping stale changes [cap:SL-26]', () => {
  const start = new TryDeck()
  start.does(blank)
  const before = start.save()
  for (const invalid of [
    [],
    [...nodes, nodes[0]],
    [node(1, 7, 'Unknown')],
    [node(1, null, ' '), node(2, 1, 'Valid')],
    [node(1, 2, 'A'), node(2, 1, 'B')],
  ]) {
    expect(start.tries({ ...create, nodes: invalid })).toHaveProperty('refused', 'invalid')
  }
  expect(start.save()).toEqual(before)
  expect(start.tries(create)).not.toHaveProperty('refused')
  const made = start.save()
  for (const bad of [
    { ...promote, id: 1 },
    { ...move, id: 1 },
    { ...move, id: 3 },
    { ...move, index: 2 },
    { ...rename, id: 10 },
    { ...select, action: 'remove', id: 1 },
    { ...select, action: 'demote', id: 2 },
  ]) {
    expect(start.tries(bad)).toHaveProperty('refused', 'invalid')
  }
  expect(start.save()).toEqual(made)
  expect(bothOrders(made, [move], [rename])).toMatchObject({ clash: true })
  expect(bothOrders(made, [rename], [{ edit: 'deleteShapes', shapes: [place] }])).toMatchObject({ clash: true })
})
it('D08 keeps two diagram drawings distinct when duplicating a slide and deleting a diagram [cap:SL-26]', () => {
  const { show, host } = setup()
  try {
    expect(
      show.edit([
        create,
        {
          ...create,
          name: 'Other',
          nodes: [node(1, null, 'Independent')],
          position: { x: 675, y: 40, width: 250, height: 200 },
        },
      ]),
    ).not.toHaveProperty('refused')
    done(
      show.edit([
        { edit: 'duplicateSlide', slide: 'Slide 1' },
        { ...rename, diagram: 'Slide 2/Team' },
      ]),
    )
    expect(inspect(show)).toMatchObject({ diagram: { nodes } })
    const copy = done(decks.importOffice(done(show.exportOffice()).bytes, 'Both.pptx', { context: host.context }))
    try {
      expect(inspect(copy, 'Slide 2/Team')).toMatchObject({
        diagram: { nodes: [nodes[0], nodes[1], node(3, 2, 'Sales'), nodes[3]] },
      })
      expect(inspect(copy, 'Slide 2/Other')).toMatchObject({ diagram: { nodes: [node(1, null, 'Independent')] } })
      done(copy.edit([{ edit: 'deleteShapes', shapes: ['Slide 2/Other'] }]))
      const pack = OfficePackage.open(done(copy.exportOffice()).bytes)
      expect(checkPackage(pack)).toEqual([])
      expect(pack.paths.filter((path) => /^ppt\/diagrams\/drawing[^/]*\.xml$/.test(path))).toHaveLength(3)
    } finally {
      copy.dispose()
    }
  } finally {
    show.dispose()
  }
})
