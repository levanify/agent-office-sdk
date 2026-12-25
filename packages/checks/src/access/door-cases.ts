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
        { kind: 'give', to: 'everyone', role: 'viewer' },
        { kind: 'remove', from: 'everyone' },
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
  form = (path: string, fields: Readonly<Record<string, string>>): Sent => ({ method: 'POST', path, form: fields }),
  remove = (path: string): Sent => ({ method: 'DELETE', path })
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
  'POST /sign-out': () => [],
  'POST /sign-in': ({ book }) => [post('/sign-in', { email: `${book}@acme.test`, password: 'a long guess here' })],
  'POST /sign-in/new': ({ approval }) => [
    post('/sign-in/new', { key: approval, email: 'x@acme.test', name: 'x', password: 'a long guess here' }),
  ],
  'POST /sign-in/organisation': ({ approval, workspace }) => [
    post('/sign-in/organisation', { arrival: approval, organisation: workspace }),
  ],
  'POST /sign-in/found': ({ approval }) => [post('/sign-in/found', { arrival: approval, name: 'x' })],
  'GET /v1/sign-in': () => [get('/v1/sign-in')],
  'POST /v1/sign-in': ({ book }) => [post('/v1/sign-in', { message: `${book}.x.y` })],
  'GET /sign-in': ({ book }) => [get(`/sign-in?next=/files/${book}`)],
  'GET /sign-in/with/:name': () => [get('/sign-in/with/nobody')],
  'GET /sign-in/back/:name': ({ book }) => [get(`/sign-in/back/nobody?state=${book}&code=${book}`)],
  'POST /arrive': ({ deck }) => [form('/arrive', { email: `${deck}@acme.test`, password: 'a long guess here' })],
  'POST /arrive/organisation': ({ approval, workspace }) => [
    form('/arrive/organisation', { arrival: approval, organisation: workspace }),
  ],
  'POST /arrive/found': ({ approval }) => [form('/arrive/found', { arrival: approval, name: 'x' })],
  'POST /sign-in/trial': ({ book }) => [
    post('/sign-in/trial', {
      email: `${book}@acme.test`,
      name: 'x',
      password: 'a long guess here',
      organisation: book,
    }),
  ],
  'POST /sign-in/trial/open': ({ approval }) => [post('/sign-in/trial/open', { key: approval })],
  'POST /sign-in/back': ({ approval, workspace }) => [
    post('/sign-in/back', { arrival: approval, organisation: workspace }),
  ],
  'GET /v1/organisation': ({ book }) => [get(`/v1/organisation?organisation=${book}`)],
  'POST /arrive/back': ({ approval, workspace }) => [
    form('/arrive/back', { arrival: approval, organisation: workspace }),
  ],
  'GET /organisation/delete': () => [get('/organisation/delete')],
  'POST /organisation/delete': ({ book }) => [form('/organisation/delete', { name: book })],
  'POST /v1/organisation/delete': ({ book }) => [post('/v1/organisation/delete', { name: book })],
  'GET /organisation/move': () => [get('/organisation/move')],
  'POST /organisation/move': ({ book }) => [form('/organisation/move', { name: book })],
  'POST /organisation/move/cancel': () => [],
  'GET /.well-known/oauth-protected-resource': () => [get('/.well-known/oauth-protected-resource')],
  'GET /.well-known/oauth-protected-resource/mcp': () => [get('/.well-known/oauth-protected-resource/mcp')],
  'GET /.well-known/oauth-authorization-server': () => [get('/.well-known/oauth-authorization-server')],
  'POST /oauth/register': () => [
    post('/oauth/register', { client_name: 'x', redirect_uris: ['http://localhost:1/x'] }),
  ],
  'GET /oauth/authorize': ({ book }) => [
    get(`/oauth/authorize?client_id=${book}&redirect_uri=http://localhost:1/x&response_type=code`),
  ],
  'POST /oauth/decide': ({ book, approval }) => [
    form('/oauth/decide', { client: book, arrival: approval, choice: 'allow' }),
  ],
  'POST /oauth/token': ({ approval, book }) => [
    form('/oauth/token', {
      grant_type: 'authorization_code',
      code: approval,
      client_id: book,
      code_verifier: 'x',
      redirect_uri: 'http://localhost:1/x',
    }),
    form('/oauth/token', { grant_type: 'refresh_token', refresh_token: approval, client_id: book }),
  ],
  'POST /oauth/revoke': ({ approval }) => [form('/oauth/revoke', { token: approval })],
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
  'POST /v1/people/:id': nowhere('POST', '/v1/people/:id', { administrator: true }),
  'DELETE /v1/people/:id': nowhere('DELETE', '/v1/people/:id'),
  'POST /v1/people/:id/back': nowhere('POST', '/v1/people/:id/back', {}),
  'GET /v1/access/:id': inner('/v1/access/:id'),
  'GET /v1/approvals/:id': inner('/v1/approvals/:id'),
  'GET /v1/keys': () => [get('/v1/keys')],
  'POST /v1/keys': () => [post('/v1/keys', { name: 'x', onlyReads: 'x' })],
  'DELETE /v1/keys/:id': (ids) => every(ids).map((id) => remove(`/v1/keys/${id}`)),
  'GET /v1/signing-keys': () => [get('/v1/signing-keys')],
  'POST /v1/signing-keys': () => [post('/v1/signing-keys', { name: '' })],
  'DELETE /v1/signing-keys/:id': nowhere('DELETE', '/v1/signing-keys/:id'),
  'GET /v1/invites': () => [get('/v1/invites')],
  'POST /v1/invites': () => [post('/v1/invites', { email: 'x', administrator: true })],
  'DELETE /v1/invites/:id': nowhere('DELETE', '/v1/invites/:id'),
  'POST /v1/workspaces': () => [post('/v1/workspaces', { name: '' })],
  'POST /v1/teams': () => [post('/v1/teams', { name: '' })],
  'POST /v1/teams/:id/members': nowhere('POST', '/v1/teams/:id/members', { person: 'u_x', on: true }),
  'GET /v1/ownerless': () => [get('/v1/ownerless')],
  'POST /v1/ownerless/:id': nowhere('POST', '/v1/ownerless/:id', { person: 'u_x' }),
  'ALL /mcp': () => [post('/mcp', { jsonrpc: '2.0', id: 1, method: 'tools/list' }), get('/mcp')],
}
