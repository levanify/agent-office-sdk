export function playbackCases(title: string) {
  return [
    {
      edit: 'addInk',
      proves: 'D08',
      inputs: [
        {
          slide: 'Slide 2',
          name: 'Review',
          strokes: [
            [
              { x: 0.25, y: 0.25 },
              { x: 0.5, y: 0.75 },
              { x: 1, y: 0.5 },
            ],
          ],
        },
      ],
    },
    {
      edit: 'setBuilds',
      proves: 'D11',
      inputs: [
        {
          slide: 'Slide 1',
          builds: [
            { at: title, phase: 'entrance', durationMs: 500 },
            { at: title, phase: 'emphasis', durationMs: 600 },
            { at: title, phase: 'exit', durationMs: 400 },
          ],
        },
      ],
    },
    {
      edit: 'setNavigation',
      proves: 'D07',
      inputs: [
        { at: title, trigger: 'click', action: { slide: 'Slide 2' } },
        { at: title, trigger: 'hover', action: { sequence: ['Slide 3', 'Slide 2'] } },
        { at: title, trigger: 'click', action: { return: true } },
      ],
    },
    {
      edit: 'setHyperlink',
      proves: 'D07',
      inputs: [
        { at: title, to: 'Slide 3', part: { find: 'grew' } },
        { at: title, to: 'https://example.com/?a=1&b=2', whole: true },
      ],
    },
  ]
}
