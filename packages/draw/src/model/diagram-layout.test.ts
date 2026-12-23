import { attribute, childrenOf, child, everyElement, type Element } from '@office/ooxml'
import { expect, it } from 'vitest'
import { diagramLayout } from './diagram-model.ts'

const named = (root: Element, name: string) => [...everyElement(root)].filter((one) => one.name === name)
const kindOf = (node: Element) => attribute(child(node, 'dgm:alg'), 'type')

it.each(['down', 'right'] as const)(
  'D08 F04 tells Office how to draw each item of a %s diagram with its words, so that saving there keeps them [cap:SL-26] [cap:DO-40]',
  (way) => {
    const layout = diagramLayout(way),
      nodes = named(layout, 'dgm:layoutNode'),
      showing = nodes.filter((node) => attribute(child(node, 'dgm:presOf'), 'axis') === 'self'),
      boxes = showing.filter((node) => kindOf(node) === 'tx')
    expect(boxes.map((node) => attribute(child(node, 'dgm:shape'), 'type'))).toEqual(['rect', 'rect'])
    expect(showing.filter((node) => kindOf(node) === 'conn')).toHaveLength(1)
    for (const node of nodes.filter((one) => kindOf(one) === 'hierRoot'))
      expect(childrenOf(node, 'dgm:layoutNode').map(kindOf)).toEqual(['tx', 'hierChild'])
    const names = nodes.map((node) => attribute(node, 'name'))
    expect(new Set(names).size).toBe(names.length)
    const loops = named(layout, 'dgm:forEach')
    for (const loop of loops) {
      const again = attribute(loop, 'ref')
      if (again !== undefined) expect(loops.map((one) => attribute(one, 'name'))).toContain(again)
    }
    for (const limit of named(layout, 'dgm:constr'))
      for (const key of ['forName', 'refForName'])
        if (attribute(limit, key) !== undefined) expect(names).toContain(attribute(limit, key))
  },
)
