import { decks, type DeckEdit } from '@office/deck'
import { boldRed, oldFile } from '../../../src/decks/ppt-file.ts'
import { deck, good, host, type Specimen } from '../specimen.ts'

const place = (x: number, y: number, width: number, height: number) => ({
  x,
  y,
  width,
  height,
  rotation: 0,
  flipH: false,
  flipV: false,
})
const slide = (title: string): DeckEdit => ({ edit: 'addSlide', where: 'end', layout: 'Title Only', title })
const shape = (name: string, x: number, text = name): DeckEdit => ({
  edit: 'addShape',
  slide: 'Slide 1',
  kind: 'rect',
  name,
  position: place(x, 160, 140, 90),
  text,
})
const numbers = 'Slide 1/Steps'
function fromPowerPoint97(): Uint8Array {
  const old = oldFile({
      slides: [
        {
          notes: 'Say it slowly',
          boxes: [
            { kind: 1, place: [288, 173, 5_472, 893], placeholder: 0x0d, text: { type: 0, words: 'Old title' } },
            { kind: 1, place: [288, 1_008, 5_472, 2_000], placeholder: 0x0e, text: { type: 1, words: 'One\rTwo' } },
            {
              kind: 202,
              place: [576, 2_304, 1_728, 2_592],
              text: { type: 4, words: 'Red page', styles: boldRed(3, 5) },
            },
            { kind: 3, place: [2_880, 2_304, 3_456, 2_592], looks: [[0x181, 0x000000ff]] },
          ],
        },
        {
          boxes: [{ kind: 1, place: [288, 173, 5_472, 893], placeholder: 0x0d, text: { type: 0, words: 'Second' } }],
        },
      ],
    }),
    session = good(decks.importOffice(old, 'Old.ppt', host()))
  try {
    return good(session.exportOffice()).bytes
  } finally {
    session.dispose()
  }
}

export const exchangeDecks: readonly Specimen[] = [
  {
    name: 'slide-numbers',
    program: 'PowerPoint',
    make: () =>
      deck(
        [slide('First'), slide('Second'), slide('Third')],
        [{ edit: 'setSlideNumbers', format: 'Page {n}', start: 5 }],
        [{ edit: 'setFooter', text: 'Harbour board' }],
        [{ edit: 'setFooter', slides: ['Slide 2'], text: null }],
        [{ edit: 'moveSlides', slides: ['Slide 3'], where: 'start' }],
      ),
    claims: [
      {
        line: 'D06',
        caps: ['SL-09'],
        did: 'slides count from 5, the last one moves to the front, and the footer is taken off one slide. PowerPoint numbers them again',
        file: { slides: 3, 'first slide number': 5, 'Slide 1/Title 1 words': 'Third' },
        printed: {
          pages: 3,
          'page 1 says Third': true,
          'page 1 says Page 5': true,
          'page 1 says Harbour board': true,
          'page 2 says First': true,
          'page 2 says Page 6': true,
          'page 2 says Harbour board': true,
          'page 3 says Second': true,
          'page 3 says Page 7': true,
          'page 3 says Harbour board': false,
        },
      },
    ],
  },
  {
    name: 'numbered-steps',
    program: 'PowerPoint',
    make: () =>
      deck(
        [slide('Steps')],
        [
          {
            edit: 'addShape',
            slide: 'Slide 1',
            kind: 'rect',
            name: 'Steps',
            position: place(60, 140, 500, 260),
            text: 'Plan\nBuild\nHull\nDeck\nSail',
          },
        ],
        [{ edit: 'setParagraphStyle', at: numbers, style: { align: 'left', bullet: { numbers: '1.', from: 4 } } }],
        [
          {
            edit: 'setParagraphStyle',
            at: numbers,
            part: { paragraphs: [3, 4] },
            style: { level: 2, bullet: { numbers: 'a)' } },
          },
        ],
        [{ edit: 'moveParagraphs', at: numbers, paragraphs: [5], to: 2 }],
      ),
    claims: [
      {
        line: 'D07',
        caps: ['SL-12'],
        did: 'a numbered list starts at 4, two items go one level down with letters, and the last item moves up. PowerPoint counts again',
        file: {
          'Slide 1/Steps words': 'Plan\nSail\nBuild\nHull\nDeck',
          'Slide 1/Steps paragraph 2 numbers': 'arabicPeriod from 4',
          'Slide 1/Steps paragraph 3 level': 0,
          'Slide 1/Steps paragraph 4 level': 1,
          'Slide 1/Steps paragraph 5 level': 1,
          'Slide 1/Steps paragraph 5 numbers': 'alphaLcParenR from 1',
        },
        printed: { 'page 1 says 4. Plan 5. Sail 6. Build a) Hull b) Deck': true },
      },
    ],
  },
  {
    name: 'diagram-notes-and-chart',
    program: 'PowerPoint',
    make: () =>
      deck(
        [slide('Crew'), slide('Cargo')],
        [
          {
            edit: 'setDiagram',
            action: 'create',
            slide: 'Slide 1',
            name: 'Team',
            layout: 'down',
            position: { x: 80, y: 120, width: 700, height: 300 },
            nodes: [
              { id: 1, parent: null, text: 'Captain' },
              { id: 2, parent: 1, text: 'Engine' },
              { id: 3, parent: 1, text: 'Bridge' },
              { id: 4, parent: 3, text: 'Radio' },
            ],
          },
          {
            edit: 'addChart',
            on: 'Slide 2',
            kind: 'bar',
            title: 'Tons',
            data: { labels: ['North', 'South'], series: [{ name: 'Tons', values: [120, 80] }] },
          },
          { edit: 'setNotes', slide: 'Slide 1', text: 'Name the crew' },
          { edit: 'setNotes', slide: 'Slide 2', text: 'Name the tons' },
        ],
        [{ edit: 'setDiagram', diagram: 'Slide 1/Team', action: 'promote', id: 4 }],
        [{ edit: 'setDiagram', diagram: 'Slide 1/Team', action: 'move', id: 4, parent: 2, index: 0 }],
        [{ edit: 'setDiagram', diagram: 'Slide 1/Team', action: 'rename', id: 2, text: 'Engine room' }],
        [{ edit: 'setDiagram', diagram: 'Slide 1/Team', action: 'layout', layout: 'right' }],
      ),
    claims: [
      {
        line: 'D06',
        caps: ['SL-26', 'SL-56'],
        did: 'an item of a diagram moves up one level and then below another, one gets a new text and the diagram turns to the right. It keeps its items and who stands under whom, beside a chart with its figures, and notes. The look of the diagram and of the chart is not compared',
        file: {
          slides: 2,
          'Slide 1/Team diagram 1': 'Captain > Bridge | Captain > Engine room | Engine room > Radio',
          'Slide 1 notes': 'Name the crew',
          'Slide 2 notes': 'Name the tons',
          'Slide 2 chart 1 kinds': 'barChart',
          'Slide 2 chart 1 series 1 name': 'Tons',
          'Slide 2 chart 1 series 1 values': '0=120; 1=80',
          'Slide 2 chart 1 series 1 labels': '0=North; 1=South',
        },
        printed: {
          pages: 2,
          'page 1 says Captain': true,
          'page 1 says Radio': true,
          'page 1 says Engine room': true,
          'page 1 says Bridge': true,
          'page 2 says South': true,
        },
      },
    ],
  },
  {
    name: 'transitions',
    program: 'PowerPoint',
    make: () =>
      deck(
        [slide('First'), slide('Second'), slide('Third'), slide('Fourth')],
        [
          { edit: 'setSlide', slide: 'Slide 1', transition: 'fade', transitionSpeed: 'med', advanceMs: 3000 },
          { edit: 'setSlide', slide: 'Slide 2', transition: 'push', transitionSpeed: 'slow' },
          { edit: 'setSlide', slide: 'Slide 3', transition: 'morph', transitionSpeed: 'slow', advanceMs: 4500 },
        ],
        [
          { edit: 'setText', at: 'Slide 1/Title 1', text: 'Opening' },
          { edit: 'setText', at: 'Slide 2/Title 1', text: 'Middle' },
        ],
      ),
    claims: [
      {
        line: 'D06',
        caps: ['SL-58'],
        did: 'titles change, and each slide keeps its transition, the speed and the time after which it goes on, and PowerPoint names the transition and the time itself. How it plays is not compared',
        file: {
          'Slide 1/Title 1 words': 'Opening',
          'Slide 1 transition': 'fade',
          'Slide 1 transition speed': 'med',
          'Slide 1 goes on after': 3000,
          'Slide 2/Title 1 words': 'Middle',
          'Slide 2 transition': 'push',
          'Slide 2 transition speed': 'slow',
          'Slide 3 transition': 'morph',
          'Slide 3 transition speed': 'slow',
          'Slide 3 goes on after': 4500,
          'Slide 4 transition': 'none',
        },
        live: {
          'Slide 1 transition': 'entry effect fade',
          'Slide 1 goes on after': 3,
          'Slide 2 transition': 'entry effect push left',
          'Slide 3 transition': 'entry effect morph by object',
          'Slide 3 goes on after': 4.5,
          'Slide 4 transition': 'entry effect none',
          'Slide 4 effects': 0,
        },
      },
    ],
  },
  {
    name: 'animations',
    program: 'PowerPoint',
    make: () =>
      deck(
        [slide('Arrivals')],
        [shape('Boat', 40), shape('Crane', 200), shape('Truck', 360), shape('Gate', 520), shape('Guard', 680)],
        [{ edit: 'groupShapes', shapes: ['Slide 1/Gate', 'Slide 1/Guard'], group: true }],
        [
          {
            edit: 'setBuilds',
            slide: 'Slide 1',
            builds: [
              { at: 'Slide 1/Boat', phase: 'entrance', durationMs: 500 },
              { at: 'Slide 1/Crane', phase: 'entrance', durationMs: 700 },
              { at: 'Slide 1/Truck', phase: 'emphasis', durationMs: 800, delayMs: 250 },
              { at: 'Slide 1/Group 7', phase: 'exit', durationMs: 900, delayMs: 100 },
            ],
          },
        ],
        [{ edit: 'deleteShapes', shapes: ['Slide 1/Crane'] }],
      ),
    claims: [
      {
        line: 'D06',
        caps: ['SL-59'],
        did: 'one of four animated shapes is deleted. The other two and a group keep their order, effect, start, delay and length, and PowerPoint names each effect, its shape and its length itself. How they play is not compared',
        file: {
          'Slide 1 builds': 3,
          'Slide 1 build 1 shape': 'Boat',
          'Slide 1 build 1 phase': 'entrance',
          'Slide 1 build 1 starts': 'afterEffect',
          'Slide 1 build 1 waits': 0,
          'Slide 1 build 1 lasts': 500,
          'Slide 1 build 2 shape': 'Truck',
          'Slide 1 build 2 phase': 'emphasis',
          'Slide 1 build 2 starts': 'afterEffect',
          'Slide 1 build 2 waits': 250,
          'Slide 1 build 2 lasts': 800,
          'Slide 1 build 3 shape': 'Group 7',
          'Slide 1 build 3 phase': 'exit',
          'Slide 1 build 3 starts': 'afterEffect',
          'Slide 1 build 3 waits': 100,
          'Slide 1 build 3 lasts': 900,
        },
        live: {
          'Slide 1 effects': 3,
          'Slide 1 effect 1 shape': 'Boat',
          'Slide 1 effect 1 kind': 'animation type fade',
          'Slide 1 effect 1 leaves': false,
          'Slide 1 effect 1 lasts': 500,
          'Slide 1 effect 2 shape': 'Truck',
          'Slide 1 effect 2 kind': 'animation type grow shrink',
          'Slide 1 effect 2 leaves': false,
          'Slide 1 effect 2 lasts': 800,
          'Slide 1 effect 3 shape': 'Group 7',
          'Slide 1 effect 3 kind': 'animation type fade',
          'Slide 1 effect 3 leaves': true,
          'Slide 1 effect 3 lasts': 900,
        },
      },
    ],
  },
  {
    name: 'powerpoint-97-deck-as-pptx',
    program: 'PowerPoint',
    make: fromPowerPoint97,
    claims: [
      {
        line: 'F01',
        caps: ['SL-55'],
        did: 'an old PPT, written by our own test tool, is read and saved as PPTX. PowerPoint saves that and we read it again. A PPT that PowerPoint wrote itself is not compared',
        file: {
          slides: 2,
          width: 720,
          height: 540,
          'Slide 1 order': 'Shape 1 | Shape 2 | Text 3 | Shape 4',
          'Slide 1/Shape 1 words': 'Old title',
          'Slide 1/Shape 2 words': 'One\nTwo',
          'Slide 1/Text 3 words': 'Red page',
          'Slide 1/Text 3 paragraph 1 bold': true,
          'Slide 1/Text 3 paragraph 1 size': 28,
          'Slide 1/Text 3 paragraph 1 colour': 'FF0000',
          'Slide 1/Text 3 x': 72,
          'Slide 1/Text 3 y': 288,
          'Slide 1/Text 3 wide': 144,
          'Slide 1/Text 3 tall': 36,
          'Slide 1/Shape 4 shape': 'ellipse',
          'Slide 1/Shape 4 fill': 'FF0000',
          'Slide 1 notes': 'Say it slowly',
          'Slide 2 order': 'Shape 1',
          'Slide 2/Shape 1 words': 'Second',
        },
        live: { slides: 2, 'Slide 1/Shape 4 left': 360, 'Slide 1/Text 3 size': 28 },
        printed: { pages: 2, 'page 1 says Red page': true, 'page 2 says Second': true },
      },
    ],
  },
]
