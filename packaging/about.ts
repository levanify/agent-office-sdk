interface Described {
  readonly says: string
  readonly preview?: true
}
const packages: Readonly<Record<string, Described>> = {
  board: { says: 'Boards, frames, media and diagrams', preview: true },
  table: { says: 'Relational tables and workflows', preview: true },
  pdf: { says: 'PDF reading and editing', preview: true },
  'office-addins': { says: 'Excel and PowerPoint host adapters', preview: true },
  core: { says: 'Edits, changes, undo and the actions of Agent Office' },
  ooxml: { says: 'Reads and writes the parts of Office files' },
  draw: { says: 'Fonts, text, shapes and charts' },
  sheet: { says: 'Spreadsheets: the engine and the editor' },
  deck: { says: 'Decks: the engine' },
  doc: { says: 'Documents: the engine' },
  server: { says: 'The server: files, access, history, live editing, HTTP and MCP' },
  react: { says: 'The workspace as a React component' },
}
export const about: Readonly<Record<string, string>> = Object.fromEntries(
  Object.entries(packages).map(([name, { says, preview }]) => [
    name,
    (preview === true ? 'Preview: ' : 'Beta: ') + says,
  ]),
)
