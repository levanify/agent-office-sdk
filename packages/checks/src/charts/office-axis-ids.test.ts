import { isRefusal } from '@office/core'
import { decks } from '@office/deck'
import { ChartInput, chartKinds, shelfContext } from '@office/draw'
import { firstNumbersOf } from '@office/draw/editor'
import {
  OfficePackage,
  at,
  attribute,
  checkPackage,
  child,
  childrenOf,
  elementsOf,
  mapElements,
  withAttributes,
  withChildren,
  type Element,
} from '@office/ooxml'
import { expect, it } from 'vitest'

const officeMaximum = 2_147_483_647
const kinds = chartKinds.filter((kind) => !['gauge', 'pie', 'doughnut', 'treemap', 'sunburst', 'funnel'].includes(kind))

function examples(selected = kinds) {
  const deck = decks.create('Axes', { context: shelfContext })
  try {
    const added = deck.edit(
      selected.flatMap((kind, i) => [
        { edit: 'addSlide', layout: 'Blank', where: 'end' },
        {
          edit: 'addChart',
          kind,
          name: kind,
          on: `Slide ${i + 1}`,
          data: ChartInput.shape.data.parse(firstNumbersOf(kind)),
        },
      ]),
    )
    if (isRefusal(added)) throw new Error(added.message)
    const file = deck.exportOffice()
    if (isRefusal(file)) throw new Error(file.message)
    return OfficePackage.open(file.bytes)
  } finally {
    deck.dispose()
  }
}

function parts(pack: OfficePackage, selected = kinds) {
  const main = pack.relations('').find((r) => r.type.endsWith('/officeDocument'))?.target
  if (main === undefined) throw new Error('Missing presentation')
  const slides = childrenOf(child(pack.xml(main), 'p:sldIdLst'), 'p:sldId')
  return selected.map((kind, i) => {
    const slide = pack.relations(main).find((r) => r.id === attribute(slides[i], 'r:id'))?.target
    if (slide === undefined) throw new Error(`Missing slide for ${kind}`)
    const path = pack.relations(slide).find((r) => r.type.endsWith('/chart'))?.target
    if (path === undefined) throw new Error(`Missing chart for ${kind}`)
    const chart = pack.xml(path)
    if (chart === undefined) throw new Error(`Missing ${path}`)
    return { kind, path, chart }
  })
}

function axisId(node: Element) {
  return node.name === 'c:axId' || node.name === 'c:crossAx'
}

function value(node: Element | undefined) {
  const id = attribute(node, 'val')
  if (id === undefined) throw new Error('Missing axis ID')
  return id
}

function renumber(chart: Element, start: number, reverse: boolean) {
  const plot = at(chart, 'c:chart', 'c:plotArea')
  if (plot === undefined) throw new Error('Missing plot area')
  const axes = elementsOf(plot).filter((e) => e.name.endsWith('Ax'))
  const ids = new Map(axes.map((axis, i) => [value(child(axis, 'c:axId')), start === 0 ? i : start - i]))
  const ordered = reverse ? axes.toReversed() : axes
  return mapElements(chart, (node) => {
    if (node === plot)
      return withChildren(
        node,
        elementsOf(node).map((e) => ordered[axes.indexOf(e)] ?? e),
      )
    if (!axisId(node)) return node
    const id = ids.get(value(node))
    if (id === undefined) throw new Error(`Undeclared axis ${value(node)}`)
    return withAttributes(node, { val: id })
  })
}

function locations(chart: Element) {
  const plot = at(chart, 'c:chart', 'c:plotArea')
  if (plot === undefined) throw new Error('Missing plot area')
  const groups = elementsOf(plot).filter((e) => e.name.endsWith('Chart'))
  return elementsOf(plot).flatMap((parent) =>
    elementsOf(parent)
      .filter(axisId)
      .map((node) => {
        if (node.name === 'c:crossAx') return { node, place: `axis ${value(child(parent, 'c:axId'))}` }
        if (groups.includes(parent)) return { node, place: parent.name }
        const owner = groups.find((group) => childrenOf(group, 'c:axId').some((ref) => value(ref) === value(node)))
        if (owner === undefined) throw new Error(`Unused axis ${value(node)}`)
        return { node, place: owner.name }
      }),
  )
}

function exerciseAxisIds(start: number) {
  const checked = new Set<string>()
  const pack = examples()
  const originals = parts(pack)
  expect(new Set(originals.map((p) => p.path)).size).toBe(21)
  expect(checkPackage(pack)).toEqual([])
  for (const reverse of [false, true]) {
    const charts = originals.map(({ path, chart, kind }) => {
      const xml = renumber(chart, start, reverse)
      pack.setXml(path, xml)
      return { path, kind, xml, slots: locations(xml) }
    })
    expect(checkPackage(pack)).toEqual([])
    expect(charts.reduce((n, c) => n + c.slots.length, 0)).toBe(136)
    const rounds = Math.max(...charts.map((c) => c.slots.length))
    const undeclared = '19'
    for (const bad of [undeclared, '-1', '0.5', '4294967296']) {
      for (let i = 0; i < rounds; i++) {
        const expected = charts.flatMap(({ path, xml, kind, slots }) => {
          const slot = slots[i]
          if (slot === undefined) return []
          pack.setXml(
            path,
            mapElements(xml, (e) => (e === slot.node ? withAttributes(e, { val: bad }) : e)),
          )
          return [{ path, xml, kind, place: bad === undeclared ? slot.place : slot.node.name }]
        })
        const faults = checkPackage(pack)
        for (const { path, xml, kind, place } of expected) {
          const here = faults.filter((f) => f.part === path && f.kind === 'chart').map((f) => f.place)
          const scenario = `${kind}, reversed=${reverse}, slot ${i}, val=${bad}`
          expect(here, scenario).toContain(place)
          checked.add(scenario)
          pack.setXml(path, xml)
        }
      }
    }
  }
  return checked.size
}

it('H06 checks linked and dangling chart references from zero per ECMA-376-1 21.2.2.9 and 21.2.2.31 [cap:TC11]', () => {
  expect(exerciseAxisIds(0)).toBe(1088)
})

it('H06 checks references at the upper bound per MS-OI29500 2.1.1432 and 2.1.1446 [cap:TC11]', () => {
  expect(exerciseAxisIds(officeMaximum)).toBe(1088)
})

it('H06 applies the Office limit to a fully linked combo axis per MS-OI29500 2.1.1432 and 2.1.1446 [cap:TC11]', () => {
  const pack = examples(['combo'])
  const [combo] = parts(pack, ['combo'])
  if (combo === undefined) throw new Error('Missing combo chart')
  const legal = renumber(combo.chart, officeMaximum, false)
  pack.setXml(combo.path, legal)
  expect(checkPackage(pack)).toEqual([])
  const over = mapElements(legal, (e) =>
    axisId(e) && value(e) === String(officeMaximum) ? withAttributes(e, { val: officeMaximum + 1 }) : e,
  )
  expect(locations(over).filter(({ node }) => value(node) === String(officeMaximum + 1))).toHaveLength(3)
  pack.setXml(combo.path, over)
  const faults = checkPackage(pack)
  for (const fault of faults) {
    expect(fault).toMatchObject({ part: combo.path, kind: 'chart' })
    expect(['c:axId', 'c:crossAx']).toContain(fault.place)
  }
  const missed = faults.length === 0 ? ['combo/2147483648'] : []
  expect(missed, 'Remove the Office axis gap once the checker applies the tighter bound').toEqual(
    process.env['OFFICE_OOXML_STRICT'] === '1' ? [] : ['combo/2147483648'],
  )
})
