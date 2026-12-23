import { deck, type Specimen } from '../specimen.ts'

export const basicDecks: readonly Specimen[] = [
  {
    name: 'shapes',
    program: 'PowerPoint',
    make: () =>
      deck(
        [{ edit: 'addSlide', where: 'end', layout: 'Title Only', title: 'Harbour review' }],
        [
          {
            edit: 'addShape',
            slide: 'Slide 1',
            kind: 'rect',
            position: { x: 60, y: 140, width: 240, height: 80, rotation: 0, flipH: false, flipV: false },
            text: 'North berth',
          },
          {
            edit: 'addShape',
            slide: 'Slide 1',
            kind: 'ellipse',
            position: { x: 400, y: 140, width: 120, height: 60, rotation: 30, flipH: false, flipV: false },
          },
        ],
      ),
    claims: [
      {
        line: 'D08',
        did: 'two shapes are placed, one of them turned by 30 degrees',
        file: { 'Slide 1 order': 'Title 1 | Rectangle 2 | Oval 3', 'Slide 1/Title 1 words': 'Harbour review' },
        live: {
          'Slide 1/Rectangle 2 left': 60,
          'Slide 1/Rectangle 2 top': 140,
          'Slide 1/Rectangle 2 width': 240,
          'Slide 1/Rectangle 2 height': 80,
          'Slide 1/Oval 3 rotation': 30,
        },
      },
    ],
  },
]
