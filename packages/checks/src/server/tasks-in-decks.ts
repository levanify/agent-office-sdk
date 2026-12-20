import type { Fields, Step, Task } from './finance-tasks.ts'

const slide = (title: string): Fields => ({ edit: 'addSlide', layout: 'Title Only', where: 'end', title })
const deck = (title: string, ...edits: readonly Fields[]): Step => ({ makes: 'deck', type: 'deck', title, edits })
const edits = (...all: readonly Fields[]): Step => ({ of: 'deck', edits: all })
const reads: Step = { act: 'fetch', with: { id: '{deck}', what: 'content' } }, looks: Step = { act: 'fetch', with: { id: '{deck}', what: 'picture', place: 'Slide 1' } }
const table = (on: string, content: readonly (readonly string[])[]): Fields => ({ edit: 'addTable', slide: on, position: { x: 60, y: 140, width: 600 }, content, headingRow: true })
const growth: Fields = { edit: 'addChart', on: 'Slide 1', kind: 'column', title: 'Revenue, EUR million', data: { labels: ['2024', '2025'], series: [{ name: 'Revenue', values: [112, 131] }] } }

export const tasksInDecks: readonly Task[] = [
  {
    name: 'make a short deck', asked: 'Make a deck "Norrfjord for the board" with three slides: a title, the reasons to buy (cheap against its peers, new ships from 2027, no debt), and the next steps (visit in May, offer in June). Confirm that presentation controls stay private until I share the show.',
    given: [],
    does: [
      { makes: 'board', type: 'deck', title: 'Norrfjord for the board' }, { act: 'fetch', with: { id: '{board}' } },
      { of: 'board', edits: [{ edit: 'addSlide', layout: 'Title Slide', where: 'end', title: 'Norrfjord Shipping' }, { edit: 'addSlide', layout: 'Title and Content', where: 'end', title: 'Three reasons to buy', texts: ['Cheap against its peers\nNew ships from 2027\nNo debt'] }, { edit: 'addSlide', layout: 'Title and Content', where: 'end', title: 'Next steps', texts: ['Visit in May\nOffer in June'] }] },
      { refused: 'not_allowed', step: { act: 'session', with: { id: '{board}', command: { action: 'inspect' } } } },
    ],
    finds: { board: ['deck', 'Norrfjord for the board'] },
    holds: [{ of: 'board', at: 'Slide 2', says: ['peers', '2027', 'debt'] }, { of: 'board', at: 'Slide 3', says: ['May', 'June'] }],
  },
  {
    name: 'change the year everywhere', asked: 'Use the Lindqvist Foods deck of last year for this one: 2025 becomes 2026 on every slide and in the notes.',
    given: [deck('Lindqvist Foods outlook', slide('Outlook for 2025'), slide('Prices rose in 2025'), { edit: 'setNotes', slide: 'Slide 2', text: 'Speak about the 2025 harvest' })],
    does: [reads, edits({ edit: 'replaceText', find: '2025', replacement: '2026' }, { edit: 'setNotes', slide: 'Slide 2', text: 'Speak about the 2026 harvest' })],
    holds: [{ of: 'deck', says: ['Outlook for 2026', 'Prices rose in 2026', '2026 harvest'], neverSays: ['2025'] }],
  },
  {
    name: 'draw the growth on a slide', asked: 'Add a slide to the Saltmarsh Energy deck with a column chart of the revenue: 100 in 2023, 112 in 2024 and 131 in 2025. The title of the slide says what one sees.',
    given: [deck('Saltmarsh Energy results', slide('Results'))],
    does: [reads, edits(slide('Revenue grew by 31% in two years'), { edit: 'addChart', on: 'Slide 2', kind: 'column', title: 'Revenue', data: { labels: ['2023', '2024', '2025'], series: [{ name: 'Revenue', values: [100, 112, 131] }] } })],
    holds: [{ of: 'deck', at: 'Slide 2', says: ['column chart', '2023 | 100', '2025 | 131'] }],
  },
  {
    name: 'bring a chart up to date', asked: 'Add 2026 with 148 to the chart on the first slide of the Harbour Lane deck.',
    given: [deck('Harbour Lane growth', slide('Harbour Lane grows'), growth)],
    does: [reads, edits({ edit: 'setChartData', chart: 'Slide 1/Chart 2', data: { labels: ['2024', '2025', '2026'], series: [{ name: 'Revenue', values: [112, 131, 148] }] } })],
    holds: [{ of: 'deck', says: ['2024 | 112', '2025 | 131', '2026 | 148'] }],
  },
  {
    name: 'write what to say', asked: 'Write notes for the speaker on the slide about margins in the Pinecroft deck: the margin fell because of energy prices, and it is back in the third quarter.',
    given: [deck('Pinecroft quarter', slide('Revenue'), slide('Margins fell to 18%'))],
    does: [reads, edits({ edit: 'setNotes', slide: 'Slide 2', text: 'The margin fell because of energy prices. It is back in the third quarter.' })],
    holds: [{ of: 'deck', at: 'Slide 2/Notes', says: ['energy prices', 'third quarter'] }],
  },
  {
    name: 'tidy up the order', asked: 'In the Brackwater deck, the summary comes first, and the slide "Old numbers" goes.',
    given: [deck('Brackwater review', slide('Background'), slide('Old numbers'), slide('Summary'))],
    does: [reads, edits({ edit: 'moveSlides', slides: ['Slide 3'], where: 'start' }, { edit: 'deleteSlides', slides: ['Slide 3'] })],
    holds: [{ of: 'deck', at: 'Slide 1', says: ['Summary'] }, { of: 'deck', at: 'Slide 2', says: ['Background'] }, { of: 'deck', neverSays: ['Old numbers'] }],
  },
  {
    name: 'put the logo on', asked: 'Here is the logo of Dunlin Steel, logo.png. Put it at the top right of the first slide.',
    given: [deck('Dunlin Steel credit', slide('Dunlin Steel'))],
    does: [reads, { sends: 'logo', name: 'logo.png', what: 'picture' }, edits({ edit: 'addPicture', at: 'Slide 1', upload: '{logo}', description: 'The logo of Dunlin Steel', position: { x: 840, y: 20, width: 80 } }), looks],
    holds: [{ saved: 'deck', part: 'slides/', has: ['<p:pic>', 'The logo of Dunlin Steel'] }],
  },
  {
    name: 'hide the backup', asked: 'Hide the backup slide of the Marlowe Textiles deck, and put page numbers and "Confidential" at the bottom of every slide.',
    given: [deck('Marlowe Textiles pitch', slide('Why Marlowe'), slide('Backup: prices of cotton'))],
    does: [reads, edits({ edit: 'setSlide', slide: 'Slide 2', hidden: true }, { edit: 'setFooter', number: true, text: 'Confidential' })],
    holds: [{ saved: 'deck', part: 'slides/', has: ['show="0"'] }, { saved: 'deck', part: 'slides/', has: ['Confidential', 'type="slidenum"'] }],
  },
  {
    name: 'add a row and a column', asked: 'In the table of the Alder Creek deck, add a row for 2026 with a revenue of 58, and a column Margin with 11%, 12% and 13%.',
    given: [deck('Alder Creek numbers', slide('Revenue'), table('Slide 1', [['Year', 'Revenue'], ['2024', '47'], ['2025', '52']]))],
    does: [reads, edits({ edit: 'insertTableRows', table: 'Slide 1/Table 2', before: 4, content: [['2026', '58']] }, { edit: 'insertTableColumns', table: 'Slide 1/Table 2', before: 3, content: [['Margin'], ['11%'], ['12%'], ['13%']] })],
    holds: [{ of: 'deck', says: ['Year | Revenue | Margin', '2024 | 47 | 11%', '2025 | 52 | 12%', '2026 | 58 | 13%'] }],
  },
  {
    name: 'use a slide again', asked: 'Copy the slide about Wren Foods in the Cobalt Ridge deck, and make the copy about Tern Logistics, with a price of 120.',
    given: [deck('Cobalt Ridge targets', slide('Wren Foods'), { edit: 'addShape', slide: 'Slide 1', kind: 'rect', position: { x: 60, y: 160, width: 300, height: 80 }, text: 'Price of 80' })],
    does: [reads, edits({ edit: 'duplicateSlide', slide: 'Slide 1' }), edits({ edit: 'setText', at: 'Slide 2/Title 1', text: 'Tern Logistics' }, { edit: 'setText', at: 'Slide 2/Rectangle 2', text: 'Price of 120' })],
    holds: [{ of: 'deck', at: 'Slide 1', says: ['Wren Foods', 'Price of 80'] }, { of: 'deck', at: 'Slide 2', says: ['Tern Logistics', 'Price of 120'], neverSays: ['Wren', 'Price of 80'] }],
  },
  {
    name: 'ask about a claim', asked: 'Look through the Heronsgate deck. Where a slide claims something without a number, leave a remark for Mia that asks for it. Change nothing else.',
    given: [deck('Heronsgate story', slide('Revenue grew by 12%'), slide('Customers love us'))],
    does: [reads, edits({ edit: 'addComment', at: 'Slide 2/Title 1', text: 'Mia, which number shows this?' })],
    holds: [{ of: 'deck', says: ['Revenue grew by 12%', 'Customers love us'] }, { remarks: 'deck', open: ['Mia'] }],
  },
]
