import { nextEdit, type Dice } from './random-edits.ts'
import type { Asked, TryDeck } from './try-deck.ts'

const layouts = ['Title Only', 'Two Content', 'Blank', 'Title and Content', 'Title Slide'] as const
const sizes = [
  { width: 480, height: 720, orientation: 'portrait', resizePolicy: 'fit' },
  { width: 720, height: 480, orientation: 'landscape', resizePolicy: 'crop' },
] as const
const nodes = [
  { id: 1, parent: null, text: 'Board' },
  { id: 2, parent: 1, text: 'Sales & \u{1F600}' },
  { id: 3, parent: 1, text: 'Legal' },
]
const asset = {
  vertices: [
    { x: 0, y: 1, z: 0 },
    { x: -1, y: -1, z: 0 },
    { x: 1, y: -1, z: 0 },
  ],
  triangles: [{ a: 0, b: 1, c: 2 }],
  colour: '#0077BB',
}
const share = [
  { label: 'East', values: [30, 10] },
  { label: 'West', values: [10, 50] },
]

function onTheDeck(dice: Dice, slide: string, other: string): readonly [Asked, ...(readonly Asked[])] {
  const layout = dice.one(layouts),
    position = { x: dice.to(300), y: dice.to(200), width: 100 + dice.to(300), height: 100 + dice.to(200) }
  return [
    { edit: 'setMedia', at: slide, upload: 'u_audio' },
    { edit: 'setMedia', at: slide, upload: 'u_video', poster: 'u_poster' },
    {
      edit: 'addInk',
      slide,
      strokes: [
        [
          { x: 0.1, y: 0.2 },
          { x: dice.to(10) / 10, y: 0.9 },
        ],
      ],
    },
    { edit: 'setDiagram', action: 'create', slide, layout: dice.one(['down', 'right']), nodes, position },
    {
      edit: 'setModelView',
      action: 'create',
      slide,
      position,
      asset,
      rotation: { x: 0, y: 20, z: 0 },
      camera: { distance: 4, fieldOfView: 45 },
    },
    {
      edit: 'setShapePath',
      operation: 'create',
      slide,
      vertices: [
        { x: 10, y: 20 },
        { x: 150, y: 70 },
        { x: 10, y: 140 },
      ],
    },
    { edit: 'addMekko', slide, mode: 'percent', position, series: ['Base', 'New'], columns: share },
    {
      edit: 'setTheme',
      scope: dice.one<unknown>(['all', { slide }]),
      colors: { accent1: '#115577' },
      fonts: { heading: 'Georgia' },
    },
    { edit: 'setDesignLayout', action: 'bind', layout, slide },
    { edit: 'setDesignLayout', action: 'createMaster', layout, name: `Master ${dice.to(99)}` },
    { edit: 'setDesignLayout', action: 'createLayout', layout, name: `Layout ${dice.to(99)}` },
    { edit: 'setSlideNumbers', slides: [slide], format: 'Page {n}', start: dice.to(5) },
    { edit: 'setSlideNumbers', format: '{n}' },
    { edit: 'setSection', slides: [slide], name: `Part ${dice.to(3)}`, collapsed: true },
    { edit: 'setSection', slides: [slide], where: dice.one(['start', 'end']) },
    { edit: 'setBuilds', slide, builds: [] },
    { edit: 'setPrintMaster', kind: 'handout', header: 'Header', slots: 4 },
    { edit: 'setPrintMaster', kind: 'notes', footer: 'Footer' },
    {
      edit: 'setBackground',
      slides: [slide, other],
      background: dice.one<unknown>([{ upload: 'u_logo' }, { theme: 'dark1' }, '#123456', null]),
    },
    { edit: 'setSlideSize', ...dice.one<(typeof sizes)[number]>(sizes) },
    { edit: 'addSlide', layout, where: 'end' },
    { edit: 'duplicateSlide', slide },
    { edit: 'moveSlides', slides: [slide], where: 'start' },
  ]
}
export function newerEdit(file: TryDeck, dice: Dice): Asked {
  const { slides } = file.deck,
    number = dice.to(slides.length) + 1,
    slide = `Slide ${number}`,
    other = `Slide ${dice.to(slides.length) + 1}`,
    shapes = file.shapes(number)
  if (slides.length === 0 || dice.to(4) === 0) return nextEdit(file, dice)
  const id = slides[number - 1]?.id ?? '',
    place = (shape = shapes[dice.to(shapes.length)]): string => `${id}/${shape?.id ?? ''}`,
    at = place(),
    second = place(),
    diagram = place(shapes.find((s) => s.name.startsWith('Diagram')) ?? shapes[0]),
    picture = place(shapes.find((s) => s.kind === 'picture') ?? shapes[0]),
    table = place(shapes.find((s) => s.kind === 'table') ?? shapes[0]),
    path = place(shapes.find((s) => s.name.startsWith('Freeform')) ?? shapes[0])
  if (shapes.length === 0 || dice.to(5) < 2) return dice.one(onTheDeck(dice, slide, other))
  return dice.one<Asked>([
    {
      edit: 'setMedia',
      at,
      startMs: 100,
      playback: 'automatic',
      bookmarks: [{ name: 'Middle', atMs: 200 }],
    },
    { edit: 'cropPicture', picture, left: 0.1, top: dice.to(3) / 10 },
    { edit: 'replacePicture', picture, upload: 'u_other' },
    { edit: 'setDiagram', action: 'add', diagram, item: { id: 4 + dice.to(9), parent: 1, text: 'More' } },
    { edit: 'setDiagram', action: 'remove', diagram, id: 2 },
    { edit: 'setDiagram', action: dice.one(['promote', 'demote']), diagram, id: 3 },
    { edit: 'setDiagram', action: 'rename', diagram, id: 1, text: 'Chair <' },
    { edit: 'setDiagram', action: 'layout', diagram, layout: 'right' },
    {
      edit: 'setShapePath',
      operation: dice.one(['union', 'subtract', 'intersect', 'combine', 'fragment']),
      operands: [at, second],
    },
    { edit: 'setShapePath', operation: 'insert', shape: path, contour: 0, vertex: dice.to(4), point: { x: 60, y: 60 } },
    { edit: 'setShapePath', operation: 'remove', shape: path, contour: 0, vertex: 0 },
    {
      edit: 'copyFormat',
      source: at,
      targets: [second],
      attributes: dice.one([['fill', 'line'], ['text'], ['paragraph', 'text'], ['effects']]),
    },
    {
      edit: 'setBuilds',
      slide,
      builds: [
        { at, phase: 'entrance', durationMs: 500 },
        { at: second, phase: 'exit', durationMs: 400 },
      ],
    },
    {
      edit: 'setBuilds',
      slide,
      paths: [
        {
          at,
          trigger: second,
          points: [
            { x: 0, y: 0 },
            { x: 0.1, y: 0.2 },
          ],
          durationMs: 500,
        },
      ],
    },
    { edit: 'moveParagraphs', at, paragraphs: [2], to: 1 },
    { edit: 'setHyperlink', at, to: dice.one([other, 'https://example.com/?a=1&b=2']), whole: true },
    { edit: 'setHyperlink', at, to: null, whole: true },
    {
      edit: 'setNavigation',
      at,
      trigger: dice.one(['click', 'hover']),
      action: dice.one<unknown>([{ slide: other }, { sequence: [other, slide] }, { return: true }, null]),
    },
    { edit: 'setTableLayout', table, bandedRows: false, style: 'Medium Style 2 - Accent 6' },
    { edit: 'insertTableColumns', table, before: 1 + dice.to(3) },
    { edit: 'setPosition', shapes: [at], rotation: 30, moveX: 5 },
    { edit: 'groupShapes', shapes: [at, second], group: true },
    { edit: 'groupShapes', shapes: [at], group: false },
    { edit: 'copyShapes', shapes: [at, second], to: other },
    { edit: 'deleteShapes', shapes: [at] },
  ])
}
