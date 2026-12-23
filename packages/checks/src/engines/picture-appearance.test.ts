import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { loadFonts, type Instruction } from '@office/draw'
import { at, attribute, checkPackage, everyElement, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'

const picture = 'Slide 1/Mark'
const red = () =>
  new Uint8Array(
    Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEElEQVR42mP4z8AARwzIHABvqgf5aN2vpwAAAABJRU5ErkJggg==',
      'base64',
    ),
  )
function host() {
  let next = 0
  return {
    context: () => ({
      now: '2026-12-22T11:00:00.000Z',
      author: 'local',
      ids: { next: () => 'local' + ++next },
      linked: () => undefined,
      upload: (id: string) => (id === 'red' ? red() : undefined),
    }),
  }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
function initial() {
  const show = decks.create('Effects', host())
  done(
    show.edit([
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      {
        edit: 'addPicture',
        at: 'Slide 1',
        upload: 'red',
        name: 'Mark',
        description: 'Our logo',
        position: { x: 100, y: 70, width: 120 },
      },
      {
        edit: 'addShape',
        name: 'Square',
        kind: 'rect',
        slide: 'Slide 1',
        position: { x: 300, y: 50, width: 30, height: 30, rotation: 0, flipH: false, flipV: false },
      },
    ]),
  )
  return show
}
type Show = ReturnType<typeof initial>
const style = (look: Readonly<Record<string, unknown>>, shapes = [picture]) => ({
  edit: 'setShapeStyle' as const,
  shapes,
  look,
})
const glow = { radius: 8, colour: '#2288CC' }
const reflection = { distance: 6, opacity: 0.6, length: 0.5 }
const shadow = { distance: 16, blur: 0, angle: 0, colour: '#444444' }
const line = { width: 4, colour: '#102030' }
const combined = { glow, reflection, filter: 'sepia', shadow, line } as const
const expected = {
  bounds: { x: 90, y: 60, width: 148, height: 106 },
  glow: { ...glow, opacity: 1 },
  reflection,
  filter: 'sepia',
  shadow: { ...shadow, opacity: 1 },
  border: { ...line, opacity: 1 },
}
const inspect = (show: Show) => done(show.read({ what: 'object', place: picture })).objects
const saved = (show: Show) => done(show.exportOffice()).bytes
function sheet(show: Show) {
  const pack = OfficePackage.open(saved(show))
  expect(checkPackage(pack)).toEqual([])
  const path = pack.paths.find((item) => /^ppt\/slides\/[^/]+\.xml$/.test(item)) ?? ''
  const tree = pack.xml(path)
  if (!tree) throw new Error('Missing slide')
  const image = [...everyElement(tree)].find((item) => item.name === 'p:pic')
  return {
    pack,
    path,
    xml: pack.text(path) ?? '',
    effects: at(image, 'p:spPr', 'a:effectLst'),
    blip: at(image, 'p:blipFill', 'a:blip'),
  }
}
function flattened(steps: readonly Instruction[]): Instruction[] {
  return steps.flatMap((step) =>
    step.kind === 'group' || step.kind === 'clip' ? [step, ...flattened(step.inside)] : [step],
  )
}
it('D10 composes four picture treatments and inspects transformed painted bounds through PPTX and history [cap:SL-21] [cap:SL-21-EXT] [cap:CMD-DECK-SET-SHAPE-STYLE]', async () => {
  const show = initial()
  try {
    const before = inspect(show)
    expect(show.edit([style(combined)])).not.toHaveProperty('refused')
    expect(inspect(show)).toMatchObject([{ picture: { effects: expected } }])
    const { effects, blip } = sheet(show)
    expect(attribute(at(effects, 'a:glow'), 'rad')).toBe('101600')
    expect(attribute(at(effects, 'a:outerShdw'), 'dist')).toBe('203200')
    expect(at(effects, 'a:reflection')?.attributes).toMatchObject({
      stA: '60000',
      endA: '0',
      endPos: '50000',
      dist: '76200',
      dir: '5400000',
      sy: '-100000',
    })
    expect(at(blip, 'a:duotone')?.children).toHaveLength(2)
    const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
    const page = done(show.pages(fonts)).page(0)
    const steps = flattened(page?.instructions ?? [])
    expect(
      steps.some((item) => item.kind === 'path' && item.stroke?.colour === '#2288CC' && item.stroke.width === 20),
    ).toBe(true)
    const copies = steps.filter((item) => item.kind === 'picture')
    expect(copies.length).toBeGreaterThan(2)
    expect(copies.length).toBeLessThanOrEqual(33)
    expect(copies.every((item) => item.recolour?.some((change) => change.kind === 'two_tones'))).toBe(true)
    const reflected = steps.flatMap((item) =>
      item.kind === 'group' && item.matrix[3] === -1 && item.matrix[5] === 126 ? [item.opacity ?? 1] : [],
    )
    expect(reflected.length).toBeGreaterThan(1)
    expect(reflected.every((value, i) => value >= 0 && value < (reflected[i - 1] ?? 0.61))).toBe(true)
    expect(JSON.stringify(page)).not.toContain('A reflection is not drawn')
    expect(JSON.stringify(page)).not.toContain('A glow is not drawn')
    done(show.undo())
    expect(inspect(show)).toEqual(before)
    done(show.redo())
    const copy = decks.open(done(show.save()), host())
    try {
      expect(inspect(copy)).toMatchObject([{ picture: { effects: expected } }])
    } finally {
      copy.dispose()
    }
    const reopened = done(decks.importOffice(saved(show), 'Art.pptx', host()))
    try {
      expect(done(reopened.read({ what: 'content', place: picture })).text).toMatchObject([
        { picture: { effects: expected } },
      ])
      done(reopened.edit([style({ shadow: 'none' }), { edit: 'setPosition', shapes: [picture], rotation: 90 }]))
      expect(inspect(reopened)).toMatchObject([
        { picture: { effects: { bounds: { x: 94, y: 30, width: 106, height: 140 }, reflection } } },
      ])
    } finally {
      reopened.dispose()
    }
  } finally {
    show.dispose()
  }
})
it('D10 keeps unsupported imported effects when changing one setting and refuses a conflicting graph [cap:SL-21] [cap:SL-21-EXT] [cap:CMD-DECK-SET-SHAPE-STYLE]', () => {
  const show = initial()
  try {
    done(show.edit([style({ shadow })]))
    const { pack, path, xml } = sheet(show)
    expect(xml).toContain('</a:effectLst>')
    const original = xml
      .replace('</a:effectLst>', '<a:softEdge rad="25400"/></a:effectLst>')
      .replace(/<a:blip ([^>]+)\/>/, '<a:blip $1><a:lum bright="18000"/></a:blip>')
    expect(original).toContain('a:lum')
    pack.setBytes(path, new TextEncoder().encode(original))
    const imported = done(decks.importOffice(pack.save(), 'Soft.pptx', host()))
    try {
      expect(imported.edit([style({ glow, reflection, filter: 'grayscale' })])).not.toHaveProperty('refused')
      expect(sheet(imported).xml).toContain('<a:grayscl')
      done(imported.edit([style({ glow: 'none', filter: 'blackWhite' })]))
      const { effects, blip } = sheet(imported)
      expect(attribute(at(blip, 'a:biLevel'), 'thresh')).toBe('50000')
      expect(at(blip, 'a:grayscl')).toBeUndefined()
      expect(at(effects, 'a:glow')).toBeUndefined()
      expect(at(effects, 'a:reflection')).toBeDefined()
      expect(at(effects, 'a:outerShdw')).toBeDefined()
      done(imported.edit([style({ reflection: 'none', filter: 'none' })]))
      const last = sheet(imported)
      expect(attribute(at(last.effects, 'a:softEdge'), 'rad')).toBe('25400')
      expect(attribute(at(last.blip, 'a:lum'), 'bright')).toBe('18000')
      expect(at(last.blip, 'a:biLevel')).toBeUndefined()
      expect(at(last.effects, 'a:reflection')).toBeUndefined()
    } finally {
      imported.dispose()
    }
    pack.setBytes(path, new TextEncoder().encode(xml.replace(/<a:effectLst>.*?<\/a:effectLst>/, '<a:effectDag/>')))
    const graph = done(decks.importOffice(pack.save(), 'Complex.pptx', host()))
    try {
      const before = done(graph.save())
      expect(graph.edit([style({ glow })])).toHaveProperty('refused', 'unsupported')
      expect(done(graph.save())).toEqual(before)
    } finally {
      graph.dispose()
    }
  } finally {
    show.dispose()
  }
})
it('D10 rejects mixed targets and out of range picture effects without changing the original slide [cap:SL-21] [cap:SL-21-EXT] [cap:CMD-DECK-SET-SHAPE-STYLE]', () => {
  const show = initial()
  try {
    const before = done(show.save())
    for (const look of [
      { glow: { ...glow, radius: 0 } },
      { glow: { ...glow, radius: 101 } },
      { reflection: { ...reflection, opacity: 1.01 } },
      { reflection: { ...reflection, length: 0 } },
      { reflection: { ...reflection, distance: -1 } },
      { filter: 'unknown' },
    ]) {
      expect(show.edit([style(look)])).toHaveProperty('refused', 'invalid')
    }
    expect(show.edit([style(combined, [picture, 'Slide 1/Square'])])).toHaveProperty('refused', 'invalid')
    expect(done(show.save())).toEqual(before)
    done(show.edit([style({ shadow, line })]))
    expect(inspect(show)).toMatchObject([
      {
        picture: {
          effects: { border: { width: 4 }, shadow: { distance: 16 }, bounds: { x: 98, y: 68, width: 140, height: 64 } },
        },
      },
    ])
  } finally {
    show.dispose()
  }
})
