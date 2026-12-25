import type { ActionName } from '@office/core'
import type { MarkedFiles } from './marked-files.ts'

type Input = Readonly<Record<string, unknown>>
export interface Own {
  readonly file: string
  readonly workspace: string
  readonly request: string
  readonly seen: string
}
export interface Sent {
  readonly method: string
  readonly path: string
  readonly body?: unknown
  readonly form?: Readonly<Record<string, string>>
}

const readsOf = (
  { all, book, deck, report, draft, items, approval, source, upload, folder, workspace, sheet }: MarkedFiles,
  { file }: Own,
): readonly Input[] => [
  ...all.flatMap((id) => [
    { id },
    ...[
      'outline',
      'content',
      'comments',
      'history',
      'trace',
      'checks',
      'macros',
      'addIns',
      'dependents',
      'edits',
      'picture',
      'items',
      'draft',
      'approval',
    ].map((what) => ({ id, what })),
    { id, what: 'content', revision: 1 },
    { id, what: 'comparison', since: 1 },
    { id, what: 'content', since: 1 },
  ]),
  { id: book, what: 'content', place: `${sheet}!A1:D12` },
  { id: book, what: 'trace', place: `${sheet}!B4` },
  { id: book, what: 'content', place: 'Nothing!A1' },
  { id: book, what: 'picture', place: sheet },
  { id: deck, what: 'picture', place: 'Slide 1' },
  { id: report, what: 'content', place: 'paragraph 1' },
  ...[book, file].flatMap((id) =>
    ['content', 'outline', 'draft', 'trace', 'comments', 'picture', 'history'].map((what) => ({ id, what, draft })),
  ),
  ...[draft, approval, source, upload, folder, workspace, items[0] ?? ''].flatMap((id) => [
    { id },
    { id, what: 'approval' },
    { id, what: 'history' },
    { id, what: 'items' },
    { id, what: 'items', place: 'bin' },
  ]),
]
const readsByName = {
  fetch: readsOf,
  search: ({ all, folder, workspace, sheet }) => [
    {},
    { query: sheet },
    { query: 'qx' },
    ...[...all, folder, workspace].map((where) => ({ where })),
    ...[...all, folder, workspace].map((where) => ({ where, query: 'growth' })),
  ],
  download: ({ all, book, sheet }) => [
    ...all.flatMap((id) => ['office', 'pdf', 'png', 'csv', 'original'].map((format) => ({ id, format }))),
    { id: book, format: 'office', revision: 1 },
    { id: book, format: 'csv', place: sheet },
    { id: book, format: 'office', numbersOnly: true },
  ],
  open: ({ all, folder, workspace, draft, approval }) =>
    [...all, folder, workspace, draft, approval].map((id) => ({ id })),
} as const satisfies Readonly<Record<string, (ids: MarkedFiles, own: Own) => readonly Input[]>>
export const reading: Readonly<Record<keyof typeof readsByName, (ids: MarkedFiles, own: Own) => readonly Input[]>> =
  readsByName

const based = ({ request, seen }: Own): Input => ({ request, seen: [seen], baseRevision: 0 })
const rename = [{ edit: 'rename', title: 'x' }]
export const writing: Readonly<
  Record<Exclude<ActionName, keyof typeof readsByName>, (ids: MarkedFiles, own: Own) => readonly Input[]>
> = {
  session: ({ all }) =>
    all.flatMap((id) => [
      { id, command: { action: 'inspect' } },
      { id, command: { action: 'send', session: 'show', sequence: 1, control: { action: 'next' } } },
    ]),
  upload: ({ folder, workspace }) =>
    [folder, workspace, `${workspace}/x`].map((into) => ({ name: 'x.txt', size: 3, in: into })),
  create: ({ all, folder, workspace, upload, source, book }) => [
    ...[...all, upload, source].map((from) => ({ type: 'spreadsheet', title: 'x', from })),
    ...[folder, workspace, book, `${workspace}/nowhere`].flatMap((into) =>
      ['spreadsheet', 'folder'].map((type) => ({ type, title: 'x', in: into })),
    ),
  ],
  edit: ({ all, folder, workspace, draft, book, deck, sheet, source, upload, comment }, own) => [
    ...[...all, workspace, folder].map((id) => ({ ...based(own), id, edits: rename })),
    { ...based(own), id: book, edits: [] },
    { ...based(own), id: book, edits: [{ edit: 'nothing' }] },
    { ...based(own), id: own.file, draft, edits: rename },
    { ...based(own), id: book, draft, edits: rename },
    { ...based(own), id: book, draft: 'new', edits: rename },
    {
      ...based(own),
      id: own.file,
      edits: [{ edit: 'linkTo', at: 'Sheet1!D2', artifact: book, address: `${sheet}!B4` }],
    },
    ...[book, source, upload].map((from) => ({
      ...based(own),
      id: own.file,
      edits: [{ edit: 'citeSource', at: 'Sheet1!D2', upload: from }],
    })),
    { ...based(own), id: own.file, edits: [{ edit: 'replyToComment', comment, text: 'x' }] },
    {
      ...based(own),
      id: own.file,
      edits: [{ edit: 'duplicateSlide', slide: 'Slide 1', from: { artifact: deck, revision: 1 } }],
    },
    ...[book, folder].map((id) => ({ ...based(own), id: own.workspace, edits: [{ edit: 'moveItems', ids: [id] }] })),
    { ...based(own), id: own.workspace, edits: [{ edit: 'renameFolder', id: folder, name: 'x' }] },
    { ...based(own), id: own.workspace, edits: [{ edit: 'removeEmptyFolder', id: folder }] },
    { ...based(own), id: own.workspace, edits: [{ edit: 'moveItems', ids: [own.file], in: folder }] },
  ],
  undo: ({ changes, request, draft }) => [
    ...changes.map((id) => ({ of: [id] })),
    { of: changes },
    { of: [request] },
    { of: [draft] },
  ],
  restore: ({ all, folder, workspace }) =>
    [...all, folder, workspace].flatMap((id) => [
      { id, baseRevision: 1 },
      { id, revision: 1, baseRevision: 1 },
    ]),
  merge: ({ book, deck, draft }, { file }) =>
    [book, deck, file].flatMap((id) => [
      { id, draft, baseRevision: 1 },
      { id, draft, baseRevision: 1, close: true },
    ]),
  share: ({ all, folder, workspace, book }, { file }) => [
    ...[...all, folder, workspace].flatMap((id) =>
      [
        { kind: 'give', to: 'organization:org_0001', role: 'viewer' },
        { kind: 'remove', from: 'organization:org_0001' },
        { kind: 'restrict', on: false },
        { kind: 'move', to: workspace },
      ].map((change) => ({ id, change })),
    ),
    { id: file, change: { kind: 'move', to: workspace } },
    { id: file, change: { kind: 'move', to: folder } },
    { id: file, change: { kind: 'give', to: book, role: 'viewer' } },
  ],
  delete: ({ all, folder, workspace, draft }) => [...all, folder, workspace, draft].map((id) => ({ id })),
  decide: ({ approval, draft, items, book }) => [
    { id: approval, decisions: [{ item: approval, choice: 'approve' }] },
    { id: approval, decisions: [{ item: approval, choice: 'decline' }] },
    ...items.flatMap((item) => [
      { id: draft, decisions: [{ item, choice: 'draft' }] },
      { id: book, decisions: [{ item, choice: 'main' }] },
    ]),
    { id: book, decisions: [{ item: approval, choice: 'approve' }] },
  ],
}

const get = (path: string): Sent => ({ method: 'GET', path }),
  post = (path: string, body: unknown): Sent => ({ method: 'POST', path, body }),
  form = (path: string, fields: Readonly<Record<string, string>>): Sent => ({ method: 'POST', path, form: fields })
const every = ({
  all,
  folder,
  workspace,
  draft,
  approval,
  source,
  upload,
  changes,
}: MarkedFiles): readonly string[] => [...all, folder, workspace, draft, approval, source, upload, ...changes]
const pathOf = (address: string): string => {
  const { pathname, search } = new URL(address)
  return pathname + search
}
const inner =
  (path: string): ((ids: MarkedFiles) => readonly Sent[]) =>
  (ids) =>
    every(ids).map((id) => get(path.replace(':id', id)))
const nowhere =
  (method: string, path: string, body?: unknown): ((ids: MarkedFiles) => readonly Sent[]) =>
  (ids) =>
    every(ids).map((id) => ({ method, path: path.replace(':id', id), ...(body === undefined ? {} : { body }) }))
export const coveredByActions = 'POST /v1/:action'
export const routes: Readonly<Record<string, (ids: MarkedFiles) => readonly Sent[]>> = {
  'GET /health': () => [get('/health')],
  'GET /v1/description': () => [get('/v1/description')],
  'ALL /v1/*': (ids) => every(ids).map((id) => get(`/v1/nothing/${id}`)),
  'ALL /access/*': () => [],
  'GET /.well-known/*': () => [get('/.well-known/oauth-protected-resource/mcp')],
  'GET /v1/places': (ids) => [get('/v1/places'), ...every(ids).map((id) => get(`/v1/places?file=${id}`))],
  'POST /v1/places': ({ workspace }) => [post('/v1/places', { id: workspace })],
  'GET /v1/connecting': () => [get('/v1/connecting')],
  'GET /v1/sharing/:id': (ids) =>
    every(ids).flatMap((id) => [get(`/v1/sharing/${id}`), get(`/v1/sharing/${id}?search=x`)]),
  'POST /v1/sharing/:id': nowhere('POST', '/v1/sharing/:id', { principal: 'person:x', role: 'viewer' }),
  'DELETE /v1/sharing/:id': nowhere('DELETE', '/v1/sharing/:id', { principal: 'person:x' }),
  'GET /organisation/back': () => [get('/organisation/back')],
  'POST /organisation/back': ({ workspace }) => [form('/organisation/back', { organisation: workspace })],
  'GET /v1/organisation': ({ book }) => [get(`/v1/organisation?organisation=${book}`)],
  'GET /organisation/delete': () => [get('/organisation/delete')],
  'POST /organisation/delete': ({ book }) => [form('/organisation/delete', { name: book })],
  'POST /v1/organisation/delete': ({ book }) => [post('/v1/organisation/delete', { name: book })],
  'GET /organisation/move': () => [get('/organisation/move')],
  'POST /organisation/move': ({ book }) => [form('/organisation/move', { name: book })],
  'POST /organisation/move/cancel': () => [],
  'GET /v1/files/:id/snapshot': inner('/v1/files/:id/snapshot'),
  'POST /v1/ticket': () => [post('/v1/ticket', {})],
  'GET /v1/sources/:id': inner('/v1/sources/:id'),
  'PUT /v1/uploads/:id': (ids) => [
    ...every(ids).map((id) => ({ method: 'PUT', path: `/v1/uploads/${id}?key=uk_${'0'.repeat(64)}`, body: 'x' })),
    { method: 'PUT', path: `/v1/uploads/${ids.upload}`, body: 'x' },
  ],
  'POST /v1/uploads/:id/password': nowhere('POST', '/v1/uploads/:id/password', { password: 'x' }),
  'GET /uploads/:id/password': inner('/uploads/:id/password'),
  'POST /uploads/:id/password': (ids) => every(ids).map((id) => form(`/uploads/${id}/password`, { password: 'x' })),
  'POST /v1/downloads/:id/password': nowhere('POST', `/v1/downloads/:id/password?key=ek_${'0'.repeat(64)}`, {
    password: 'x',
  }),
  'GET /downloads/:id/password': inner('/downloads/:id/password'),
  'POST /downloads/:id/password': (ids) =>
    every(ids).map((id) =>
      form(`/downloads/${id}/password`, { key: `ek_${'0'.repeat(64)}`, password: 'x', again: 'x' }),
    ),
  'GET /v1/downloads/:id': (ids) => [
    ...every(ids).map((id) => get(`/v1/downloads/${id}?key=ek_${'0'.repeat(64)}`)),
    get(pathOf(ids.download).replace(/key=.*/, `key=ek_${'0'.repeat(64)}`)),
    get(pathOf(ids.uploadAddress).replace('uploads', 'downloads')),
  ],
  'GET /v1/me': () => [get('/v1/me')],
  'GET /v1/people': () => [get('/v1/people')],
  'GET /v1/access/:id': inner('/v1/access/:id'),
  'GET /v1/approvals/:id': inner('/v1/approvals/:id'),
  'POST /v1/workspaces': () => [post('/v1/workspaces', { name: '' })],
  'GET /v1/ownerless': () => [get('/v1/ownerless')],
  'POST /v1/ownerless/:id': nowhere('POST', '/v1/ownerless/:id', { person: 'u_x' }),
  'ALL /mcp': () => [post('/mcp', { jsonrpc: '2.0', id: 1, method: 'tools/list' }), get('/mcp')],
}
