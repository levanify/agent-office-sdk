import { isPreview, type ArtifactKind } from '../packages/core/src/public.ts'

interface Described {
  readonly says: string
  readonly kind?: ArtifactKind
  readonly preview?: true
}
const packages: Readonly<Record<string, Described>> = {
  board: { says: 'Boards, frames, media and diagrams', kind: 'board' },
  table: { says: 'Relational tables and workflows', kind: 'records' },
  pdf: { says: 'PDF reading and editing', kind: 'pdf' },
  'office-addins': { says: 'Excel and PowerPoint host adapters', preview: true },
  core: { says: 'Edits, changes, undo and the actions of Agent Office' },
  ooxml: { says: 'Reads and writes the parts of Office files' },
  draw: { says: 'Fonts, text, shapes and charts' },
  sheet: { says: 'Spreadsheets: the engine and the editor', kind: 'spreadsheet' },
  deck: { says: 'Decks: the engine', kind: 'deck' },
  doc: { says: 'Documents: the engine', kind: 'document' },
  server: { says: 'The server: files, access, history, live editing, HTTP and MCP' },
  react: { says: 'The workspace as a React component' },
}
export const about: Readonly<Record<string, string>> = Object.fromEntries(
  Object.entries(packages).map(([name, { says, kind, preview }]) => [
    name,
    (preview === true || (kind !== undefined && isPreview(kind)) ? 'Preview: ' : 'Beta: ') + says,
  ]),
)
