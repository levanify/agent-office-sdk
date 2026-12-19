import type { Fields, Step, Task } from './finance-tasks.ts'

const heading = (paragraph: string): Fields => ({ paragraph, named: 'Heading 1' }), says = (paragraph: string): Fields => ({ paragraph })
const memo = (title: string, ...blocks: readonly Fields[]): Step => ({ makes: 'memo', type: 'document', title, edits: [{ edit: 'insertBlocks', where: 'end', blocks }] })
const edits = (...all: readonly Fields[]): Step => ({ of: 'memo', edits: all })
const reads: Step = { act: 'fetch', with: { id: '{memo}', what: 'content' } }

export const tasksInDocuments: readonly Task[] = [
  {
    name: 'write a memo', asked: 'Write a memo "Osterby Wind: recommendation". We recommend to buy at 15.87 SEK per share. The reasons are the fixed prices until 2031 and the low debt. The risk is the grid connection.',
    given: [],
    does: [{ makes: 'note', type: 'document', title: 'Osterby Wind: recommendation' }, { act: 'fetch', with: { id: '{note}' } }, { of: 'note', edits: [{ edit: 'insertBlocks', where: 'end', blocks: [heading('Recommendation'), says('We recommend to buy Osterby Wind at 15.87 SEK per share.'), heading('Reasons'), says('Prices are fixed until 2031, and debt is low.'), heading('Risk'), says('The grid connection may come late.')] }] }],
    finds: { note: ['document', 'Osterby Wind: recommendation'] },
    holds: [{ of: 'note', says: ['15.87', '2031', 'debt', 'grid'] }],
  },
  {
    name: 'change the conclusion', asked: 'The committee decided to hold Tamarind Hotels and not to sell. Change the sentence with the recommendation. Nothing else in the memo changes.',
    given: [memo('Tamarind Hotels memo', heading('Recommendation'), says('We recommend to sell Tamarind Hotels.'), heading('Background'), says('The hotels were built in 1998.'))],
    does: [reads, edits({ edit: 'setText', at: 'paragraph 2', part: { find: 'sell' }, text: 'hold' })],
    holds: [{ of: 'memo', says: ['Recommendation', 'hold', 'Tamarind Hotels', 'The hotels were built in 1998.'], neverSays: ['recommend to sell'] }],
  },
  {
    name: 'add a table to a memo', asked: 'At the end of the Larkspur Media memo, add a table with revenue and EBITDA: 80 and 20 in 2026, 92 and 23 in 2027.',
    given: [memo('Larkspur Media memo', heading('Numbers'), says('The plan for two years:'))],
    does: [reads, edits({ edit: 'addTable', where: 'end', content: [['EUR million', '2026', '2027'], ['Revenue', '80', '92'], ['EBITDA', '20', '23']], headingRows: 1 })],
    holds: [{ of: 'memo', at: 'table 1', says: ['Revenue | 80 | 92', 'EBITDA | 20 | 23'] }],
  },
  {
    name: 'say that it is unaudited', asked: 'Add a footnote after "EUR 80 million" in the Fenwick Marine report that says the number is unaudited.',
    given: [memo('Fenwick Marine report', says('Revenue was EUR 80 million in 2025.'))],
    does: [reads, edits({ edit: 'addFootnote', at: 'paragraph 1', behind: 'EUR 80 million', text: 'Unaudited.' })],
    holds: [{ of: 'memo', at: 'footnote', says: ['naudited'] }, { of: 'memo', says: ['Revenue was EUR 80 million in 2025.'] }, { saved: 'memo', part: 'footnotes.xml', has: ['naudited'] }],
  },
  {
    name: 'add the contents', asked: 'Put a table of contents at the start of the Quillon Motors report.',
    given: [memo('Quillon Motors report', heading('Summary'), says('Quillon sells vans.'), heading('Market'), says('The market is flat.'), heading('Valuation'), says('We use two methods.'))],
    does: [reads, edits({ edit: 'insertContents', where: 'start', from: 1, to: 3, title: 'Contents' })],
    holds: [{ saved: 'memo', part: 'document.xml', has: ['TOC \\o'] }, { of: 'memo', says: ['Quillon sells vans.', 'We use two methods.'] }],
  },
  {
    name: 'put confidential on every page', asked: 'Every page of the Cobalt Ridge paper needs "Confidential" and the page number at the bottom.',
    given: [memo('Cobalt Ridge paper', heading('Plan'), says('We open two mines.'))],
    does: [reads, edits({ edit: 'setHeaderFooter', section: 'all', kind: 'footer', pages: 'all', content: [{ paragraph: [{ text: 'Confidential\t\tPage ' }, { field: 'page' }] }] })],
    holds: [{ saved: 'memo', part: 'footer', has: ['Confidential', 'PAGE'] }],
  },
  {
    name: 'put risks before the valuation', asked: 'In the Heronsgate paper, the part about risks comes before the valuation.',
    given: [memo('Heronsgate paper', heading('Summary'), says('A short summary.'), heading('Valuation'), says('Worth 40.'), heading('Risks'), says('Rates may rise.'))],
    does: [reads, edits({ edit: 'moveBlocks', blocks: ['paragraph 5', 'paragraph 6'], where: { before: 'paragraph 3' } })],
    holds: [{ of: 'memo', says: ['A short summary.\nRisks\nRates may rise.\nValuation\nWorth 40.'] }],
  },
  {
    name: 'make a list of the conditions', asked: 'The three conditions in the Alder Creek term sheet should be a numbered list.',
    given: [memo('Alder Creek term sheet', says('The offer has three conditions:'), says('Approval of the board'), says('No change in the debt'), says('A clean audit'))],
    does: [reads, edits({ edit: 'setList', paragraphs: ['paragraph 2', 'paragraph 3', 'paragraph 4'], list: { numbers: '1.' } })],
    holds: [{ of: 'memo', says: ['Approval of the board', 'No change in the debt', 'A clean audit'] }, { saved: 'memo', part: 'word/document.xml', has: ['<w:numPr>'] }, { saved: 'memo', part: 'numbering.xml', has: ['decimal'] }],
  },
  {
    name: 'take out what is private', asked: 'The paragraph about salaries has to leave the Marlowe Textiles paper before it goes out. Nobody may find it in the Word file.',
    given: [memo('Marlowe Textiles paper', says('Marlowe makes shirts.'), says('The salary of the director is 310,000.'), says('It has three factories.'))],
    does: [reads, edits({ edit: 'deleteBlocks', blocks: ['paragraph 2'] }), { act: 'download', with: { id: '{memo}', format: 'office' } }],
    holds: [{ of: 'memo', says: ['Marlowe makes shirts.', 'It has three factories.'], neverSays: ['salary'] }, { saved: 'memo', part: 'word/', hasNot: ['310,000', 'salary'] }, { handedOut: 'memo', as: 'office' }],
  },
  {
    name: 'draw a chart in a report', asked: 'After the sentence about growth in the Dunlin Steel report, add a column chart of the revenue: 112 in 2024 and 131 in 2025.',
    given: [memo('Dunlin Steel report', says('Revenue grew by 17%.'), says('Costs were flat.'))],
    does: [reads, edits({ edit: 'addChart', where: { after: 'paragraph 1' }, kind: 'column', title: 'Revenue', data: { labels: ['2024', '2025'], series: [{ name: 'Revenue', values: [112, 131] }] } })],
    holds: [{ of: 'memo', says: ['2024 | 112', '2025 | 131', 'Costs were flat.'] }],
  },
]
