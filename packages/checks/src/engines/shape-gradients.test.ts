import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { loadFonts, type Instruction } from '@office/draw'
import { at, attribute, childrenOf, everyElement, checkPackage, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'
import { TryDeck } from '../decks/try-deck.ts'
import { bothOrders } from '../decks/two-authors.ts'

const place = 'Slide 1/Badge'
const position = { x: 50, y: 40, width: 120, height: 60, rotation: 0, flipH: false, flipV: false }
const badge = { edit: 'addShape', slide: 'Slide 1', kind: 'rect', name: 'Badge', position } as const
const middle = { at: 0.35, colour: { fixed: '#008844', opacity: 0.4 } }
const fill = {
  stops: [{ at: 1, colour: '#FFDD00' }, middle, { at: 0, colour: { theme: 'accent1' as const } }],
  angle: 0,
}
const stroke = { colour: '#144488', width: 2, dash: 'dashDot' as const }
const paint = { ...badge, look: { fill, line: stroke } }
const edit = (look: Readonly<Record<string, unknown>>, shapes = [place]) => ({
  edit: 'setShapeStyle' as const,
  shapes,
  look,
})
const change = (gradientEdit: Readonly<Record<string, unknown>>, shapes = [place]) => edit({ gradientEdit }, shapes)
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
function setup() {
  const host = new TryDeck()
  const show = decks.create('Gradient', { context: host.context })
  done(show.edit([{ edit: 'addSlide', layout: 'Blank', where: 'end' }]))
  return { show, host }
}
type Show = ReturnType<typeof decks.open>
const inspect = (show: Show) => done(show.read({ what: 'object', place })).objects?.[0]
function native(show: Show) {
  const pack = OfficePackage.open(done(show.exportOffice()).bytes)
  expect(checkPackage(pack)).toEqual([])
  const tree = pack.xml(pack.paths.find((path) => /^ppt\/slides\/[^/]+\.xml$/.test(path)) ?? '')
  const theme = pack.xml(pack.paths.find((path) => /^ppt\/theme\/[^/]+\.xml$/.test(path)) ?? '')
  if (!tree || !theme) throw new Error('Missing native slide theme')
  const accent = attribute(at(theme, 'a:themeElements', 'a:clrScheme', 'a:accent1', 'a:srgbClr'), 'val')
  const style = at(
    [...everyElement(tree)].find((item) => item.name === 'p:sp'),
    'p:spPr',
  )
  const gradient = at(style, 'a:gradFill')
  return {
    accent: '#' + accent,
    stops: childrenOf(at(gradient, 'a:gsLst'), 'a:gs'),
    line: at(style, 'a:ln'),
    gradient,
    box: at(style, 'a:xfrm'),
    pack,
  }
}
function flatten(steps: readonly Instruction[]): Instruction[] {
  return steps.flatMap((step) =>
    step.kind === 'group' || step.kind === 'clip' ? [step, ...flatten(step.inside)] : [step],
  )
}
it('D08 paints and reopens theme, opacity, ordered native stops and a dashed outline without moving the shape [cap:SL-25] [cap:CMD-DECK-ADD-SHAPE] [cap:CMD-DECK-SET-SHAPE-STYLE]', async () => {
  const { show, host } = setup()
  try {
    expect(show.edit([paint])).not.toHaveProperty('refused')
    const before = native(show)
    expect(before.accent).toMatch(/^#[A-F0-9]{6}$/i)
    expect(before.stops.map((item) => attribute(item, 'pos'))).toEqual(['0', '35000', '100000'])
    expect(attribute(at(before.stops[0], 'a:schemeClr'), 'val')).toBe('accent1')
    expect(attribute(at(before.stops[1], 'a:srgbClr', 'a:alpha'), 'val')).toBe('40000')
    expect(attribute(at(before.line, 'a:prstDash'), 'val')).toBe('dashDot')
    const stops = [
      { at: 0, colour: before.accent.toUpperCase() },
      { at: 0.35, colour: '#008844', opacity: 0.4 },
      { at: 1, colour: '#FFDD00' },
    ]
    expect(inspect(show)).toMatchObject({
      shapePlacement: { frame: position },
      shapePaint: {
        fill: { kind: 'gradient', angle: 0, stops },
        line: { width: 2, dash: 'dashDot', colour: '#144488' },
      },
    })
    const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
    const steps = flatten(done(show.pages(fonts)).page(0)?.instructions ?? [])
    expect(steps.find((item) => item.kind === 'path' && item.fill?.kind === 'linear')).toMatchObject({
      fill: { stops },
    })
    expect(steps.find((item) => item.kind === 'path' && item.stroke?.colour === '#144488')).toMatchObject({
      stroke: { width: 2, dash: [8, 6, 2, 6] },
    })
    done(
      show.edit([
        change({ action: 'move', index: 1, at: 0.6 }),
        change({ action: 'angle', angle: 75 }),
        edit({ line: { dash: 'dotted' } }),
      ]),
    )
    const after = native(show)
    expect(after.box).toEqual(before.box)
    expect(after.stops[0]).toEqual(before.stops[0])
    expect(attribute(after.stops[1], 'pos')).toBe('60000')
    expect(attribute(at(after.gradient, 'a:lin'), 'ang')).toBe('4500000')
    expect(attribute(at(after.line, 'a:prstDash'), 'val')).toBe('sysDot')
    const imported = done(decks.importOffice(after.pack.save(), 'Theme.pptx', { context: host.context }))
    try {
      const moved = [stops[0], { ...stops[1], at: 0.6 }, stops[2]]
      expect(done(imported.read({ what: 'content', place })).text).toMatchObject([
        { shapePaint: { fill: { angle: 75, stops: moved }, line: { dash: 'sysDot' } } },
      ])
    } finally {
      imported.dispose()
    }
  } finally {
    show.dispose()
  }
})
it('D08 adds, recolours and removes stops on the original two-colour gradient with undo redo and a saved snapshot [cap:SL-25] [cap:CMD-DECK-SET-SHAPE-STYLE]', () => {
  const { show, host } = setup()
  try {
    done(show.edit([{ ...badge, look: { fill: { from: '#000000', to: '#FFFFFF', angle: 90 } } }]))
    const before = inspect(show)
    expect(show.edit([change({ action: 'add', ...middle })])).not.toHaveProperty('refused')
    const inserted = inspect(show)
    expect(native(show).stops).toHaveLength(3)
    done(show.undo())
    expect(inspect(show)).toEqual(before)
    done(show.redo())
    expect(inspect(show)).toEqual(inserted)
    done(show.edit([change({ action: 'colour', index: 1, colour: '#4488CC' }), change({ action: 'remove', index: 0 })]))
    const copy = decks.open(done(show.save()), { context: host.context })
    try {
      expect(inspect(copy)).toMatchObject({
        shapePaint: {
          fill: {
            stops: [
              { at: 0.35, colour: '#4488CC', opacity: 1 },
              { at: 1, colour: '#FFFFFF' },
            ],
          },
        },
      })
    } finally {
      copy.dispose()
    }
  } finally {
    show.dispose()
  }
})
it('D08 rejects malformed gradients and mixed edits atomically and notices concurrent style changes [cap:SL-25] [cap:CMD-DECK-SET-SHAPE-STYLE]', () => {
  const { show } = setup()
  try {
    done(
      show.edit([
        { ...badge, look: { fill: { from: '#000000', to: '#FFFFFF', angle: 90 } } },
        { ...badge, name: 'Solid', look: { fill: '#004400' } },
      ]),
    )
    const before = done(show.save())
    for (const stops of [
      [],
      [middle],
      [middle, { ...middle, at: 1.1 }],
      [middle, { ...middle, colour: 'bad' }],
      Array.from({ length: 129 }, () => middle),
    ])
      expect(show.edit([edit({ fill: { angle: 90, stops } })])).toHaveProperty('refused', 'invalid')
    for (const step of [
      change({ action: 'remove', index: 0 }),
      change({ action: 'colour', index: 2, colour: '#FF0088' }),
      change({ action: 'move', index: -1, at: 0.2 }),
      change({ action: 'angle', angle: 361 }),
      change({ action: 'add', ...middle }, [place, 'Slide 1/Solid']),
      edit({ fill: '#001122', gradientEdit: { action: 'angle', angle: 30 } }),
    ])
      expect(show.edit([step])).toHaveProperty('refused', 'invalid')
    expect(done(show.save())).toEqual(before)
    expect(bothOrders(before, [change({ action: 'add', ...middle })], [edit({ line: stroke })])).toMatchObject({
      clash: true,
    })
    done(show.edit([edit({ fill: { angle: 90, stops: [middle, { ...middle, colour: '#880044' }] } })]))
    expect(native(show).stops.map((item) => attribute(at(item, 'a:srgbClr'), 'val'))).toEqual(['008844', '880044'])
  } finally {
    show.dispose()
  }
})
