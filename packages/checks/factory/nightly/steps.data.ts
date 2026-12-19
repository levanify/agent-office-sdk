export type Needs = 'the licensed models' | 'Docker' | 'Chrome' | 'LibreOffice' | 'the public workbooks' | 'a quiet computer'
export interface Step { readonly name: string; readonly does: string; readonly command: readonly string[]; readonly minutes: number; readonly needs: readonly Needs[]; readonly speaksOfModels?: true; readonly measures?: true }
export const seeds = '{three new seeds}', seed = '{a new seed}'
export const steps: readonly Step[] = [
  { name: 'rules', does: 'Every lint rule refuses and accepts its examples', command: ['packages/checks/run/rules.mjs'], minutes: 5, needs: [] },
  { name: 'types', does: 'The types fit', command: ['packages/checks/run/types.mjs'], minutes: 10, needs: [] },
  { name: 'lint', does: 'Our own rules and Oxlint, and no exception past its end date', command: ['packages/checks/run/lint.mjs'], minutes: 10, needs: [] },
  { name: 'tests', does: 'Every case', command: ['node_modules/vitest/vitest.mjs', 'run', '--reporter=dot'], minutes: 45, needs: ['Docker', 'Chrome'] },
  { name: 'contract', does: 'Nothing that a customer uses changed its meaning', command: ['packages/checks/run/contract.mjs'], minutes: 10, needs: [] },
  { name: 'copied-functions', does: 'Functions that look written twice. They are counted, and not refused', command: ['packages/checks/lint/twins.mjs', 'packages', '--list'], minutes: 5, needs: [] },
  { name: 'models', does: 'Every formula of the licensed models comes to the number that Excel saved, also after random edits', command: ['packages/checks/run/models.mjs'], minutes: 45, needs: ['the licensed models'], speaksOfModels: true, measures: true },
  { name: 'round-trip', does: 'Opening and saving the licensed models loses nothing', command: ['packages/checks/run/round-trip.mjs'], minutes: 45, needs: ['the licensed models'], speaksOfModels: true, measures: true },
  { name: 'functions', does: 'Every function gives the answer of LibreOffice', command: ['packages/checks/run/functions.mjs', '--seed', seed], minutes: 45, needs: ['LibreOffice'] },
  { name: 'public-workbooks', does: 'Public workbooks come to the numbers that Excel saved', command: ['packages/checks/run/functions-public.mjs'], minutes: 30, needs: ['the public workbooks'] },
  { name: 'doc-chains', does: 'Long random chains of document edits, of one author and of two, saved, undone and checked', command: ['packages/checks/run/doc-chains.mjs', '--seed', seed, '--count', '1000'], minutes: 60, needs: [] },
  { name: 'chart-chains', does: 'Random charts in all three file types, changed, saved and undone', command: ['packages/checks/run/charts.mjs', '5000', seed], minutes: 60, needs: [] },
  { name: 'sheet-ledger', does: 'Random keys and clicks in the real spreadsheet editor, compared with a ledger', command: ['packages/checks/run/sheet-editor.mjs', 'ledger', seeds], minutes: 30, needs: ['Chrome'] },
  { name: 'sheet-editor', does: 'Every feature of the spreadsheet editor, used in Chrome', command: ['packages/checks/run/sheet-editor.mjs'], minutes: 60, needs: ['Chrome'], speaksOfModels: true, measures: true },
  { name: 'sheet-editor-seen', does: 'What the spreadsheet editor really draws: letters, frames and counts', command: ['packages/checks/run/sheet-editor-seen.mjs'], minutes: 30, needs: ['Chrome'] },
  { name: 'typed-like-chrome', does: 'Typing, deleting and composing go as in a text field of Chrome, in all three editors', command: ['packages/checks/run/typed-like-chrome.mjs'], minutes: 30, needs: ['Chrome'] },
  { name: 'toolbar-widths', does: 'No button of a toolbar is cut or covered at any width', command: ['packages/checks/run/toolbar-widths.mjs'], minutes: 30, needs: ['Chrome'] },
  { name: 'deck-editor', does: 'Every feature of the slide editor, used in Chrome', command: ['packages/checks/run/deck-editor.mjs'], minutes: 45, needs: ['Chrome'], measures: true },
  { name: 'doc-editor', does: 'Every feature of the document editor, used in Chrome', command: ['packages/checks/run/doc-editor.mjs'], minutes: 45, needs: ['Chrome'], measures: true },
  { name: 'sheet-through-server', does: 'A spreadsheet through the real server, with several people', command: ['packages/checks/run/sheet-through-server.mjs'], minutes: 30, needs: ['Docker', 'Chrome'] },
  { name: 'deck-through-server', does: 'A deck through the real server, with several people', command: ['packages/checks/run/deck-through-server.mjs'], minutes: 30, needs: ['Docker', 'Chrome'] },
  { name: 'doc-through-server', does: 'A document through the real server, with several people', command: ['packages/checks/run/doc-through-server.mjs'], minutes: 30, needs: ['Docker', 'Chrome'] },
  { name: 'speed', does: 'How long people wait, and what a page does while nobody touches it', command: ['packages/checks/run/speed.mjs'], minutes: 45, needs: ['Docker', 'Chrome', 'a quiet computer'], measures: true },
]
