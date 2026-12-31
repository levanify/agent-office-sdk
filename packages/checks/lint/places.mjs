// The map of the codebase. A path says what a file is, where it runs and what it may use, and the rules read that from here.
// Adding a kind of file means adding one line. A file that fits no line is refused.
/** The one register of packages, lowest first. In the product each package names its own group, so adding an artifact type changes nothing here. */
export const layers = [
  ['core'],
  ['ooxml'],
  ['draw'],
  ['sheet', 'deck', 'doc', 'pdf'],
  ['server', 'react', 'office-addins'],
  ['app', 'plugin'],
]
const types = `(${[...layers[2], ...layers[3]].join('|')})`
export const engines = new Set([...layers[0], ...layers[1], ...layers[2], ...layers[3], 'office-addins'])
const actionKinds = ['reads', 'readsParts', 'writes', 'finds', 'makes', 'undoes', 'personOnly', 'needsPerson']
const place = (path, holds, runs, uses, more = {}) => ({
  path,
  pattern: new RegExp(
    `^${path.replaceAll('.', '\\.').replace('{type}', types).replaceAll('*', '[a-z0-9-]+')}(\\.hot|\\.data|\\.cases|\\.test)?\\.tsx?$`,
  ),
  folder: path.replace(/^packages\/([\w-]+|\{type\})\/src\//, '').replace(/(\/?\*)+$/, ''),
  holds,
  runs,
  uses,
  ...more,
})
const checked = [
  'access',
  'beside-chat',
  'charts',
  'contracts',
  'deck-editor',
  'decks',
  'doc-editor',
  'documents',
  'engines',
  'factory',
  'long-runs',
  'rules',
  'search',
  'served',
  'server',
  'sheet-editor',
  'speed',
]
export const libraries = new Set([
  '@agent-access/client',
  '@agent-kit/product',
  '@embedpdf/pdfium',
  '@modelcontextprotocol/client',
  '@modelcontextprotocol/ext-apps',
  '@modelcontextprotocol/sdk',
  '@napi-rs/canvas',
  '@supabase/supabase-js',
  'effect',
  'fflate',
  'harfbuzzjs',
  'hono',
  'jose',
  'linebreak',
  'pdfkit',
  'react',
  'react-dom',
  'stripe',
  'vitest',
])
export const places = [
  place('packages/core/src/maths/*', 'numbers that come out the same everywhere', 'anywhere', []),
  place(
    'packages/core/src/define/*',
    'the functions that make an edit, an action, a type or a schema. Only they may make something that lives as long as the program',
    'anywhere',
    [],
  ),
  place('packages/core/src/changes/*', 'applying and undoing changes', 'anywhere', ['define', 'maths']),
  place('packages/core/src/merge/*', 'comparing and combining two versions', 'anywhere', [
    'define',
    'changes',
    'maths',
  ]),
  place('packages/core/src/links/*', 'numbers that come from another file', 'anywhere', ['define', 'changes', 'maths']),
  place('packages/core/src/actions/*', 'the contract of one action', 'anywhere', ['define', 'changes'], {
    one: actionKinds,
  }),
  place('packages/core/src/messages/*', 'what browser and server send each other', 'anywhere', ['define', 'changes']),
  place('packages/core/src/folders/*', 'what one edit to folders should change', 'anywhere', ['define', 'changes'], {
    one: ['defineFolderEdit'],
  }),
  place('packages/ooxml/src/*/*', 'one part of reading or writing Office files', 'anywhere', [], { parts: true }),
  place('packages/{type}/src/model/*', 'what is in a file, in memory', 'anywhere', []),
  place(
    'packages/{type}/src/changing/*',
    'what several edits share: reading what was asked, changing it with a record for the undo, and saying what it touches',
    'anywhere',
    ['model', 'values', 'calculator', 'charts', 'locale', 'text'],
  ),
  place(
    'packages/{type}/src/edits/*/*',
    'one edit, or what only an undo may do, under its subject',
    'anywhere',
    ['model', 'changing', 'calculator', 'charts', 'locale', 'text'],
    { one: ['defineEdit', 'defineEditLike', 'defineInverse'] },
  ),
  place(
    'packages/office-addins/src/model/*',
    'validated host independent Office selections and bindings',
    'anywhere',
    [],
  ),
  place('packages/office-addins/src/excel/*', 'Excel selection and workbook adapters', 'anywhere', ['model']),
  place('packages/office-addins/src/powerpoint/*', 'PowerPoint presentation adapters', 'anywhere', ['model']),
  place('packages/office-addins/src/host/*', 'Office host capability and selection adapters', 'browser', [
    'model',
    'excel',
    'powerpoint',
  ]),
  place('packages/office-addins/src/editor/*', 'Office task panes', 'browser', [
    'model',
    'excel',
    'powerpoint',
    'host',
    'editor',
    'hooks',
  ]),
  place(
    'packages/office-addins/src/editor/hooks/*',
    'task pane DOM access',
    'browser',
    ['model', 'excel', 'powerpoint', 'host'],
    { page: true },
  ),
  place('packages/draw/src/sdk/*', 'local document and presentation sessions', 'anywhere', ['model', 'fonts']),
  place('packages/sheet/src/sdk/*', 'typed local workbook sessions for browsers and headless clients', 'anywhere', [
    'model',
    'changing',
    'file',
    'read',
  ]),
  place('packages/doc/src/sdk/*', 'separate Word files made from one template, without a server', 'anywhere', [
    'model',
    'edits',
    'file',
  ]),
  place(
    'packages/sheet/src/values/*',
    'how Excel reads, compares, rounds and adds values, and what makes a function',
    'anywhere',
    ['model', 'locale'],
  ),
  place('packages/sheet/src/calculator/*', 'reading formulas, and working them out in the right order', 'anywhere', [
    'model',
    'values',
    'formulas',
    'locale',
  ]),
  place(
    'packages/sheet/src/formulas/*/*',
    'one Excel function, under its subject',
    'anywhere',
    ['model', 'values', 'locale'],
    { one: ['defineFunction'] },
  ),
  place(
    'packages/{type}/src/file/*',
    'one part of an Office file',
    'anywhere',
    ['model', 'calculator', 'charts', 'edits', 'locale', 'word97', 'word97/writing'],
    { parts: true },
  ),
  place('packages/doc/src/word97/*', 'reading the binary format of Word 97 to 2003', 'anywhere', ['model'], {
    parts: true,
  }),
  place(
    'packages/doc/src/word97/writing/*',
    'writing the binary format of Word 97 to 2003',
    'anywhere',
    ['model', 'layout', 'word97'],
    { parts: true },
  ),
  place(
    'packages/draw/src/charts/*',
    'the one model of a chart, the one writer and the one painter',
    'anywhere',
    ['model', 'locale', 'fonts', 'text', 'layout'],
    { parts: true },
  ),
  place('packages/draw/src/fonts/*', 'measuring and shaping text with one set of fonts', 'anywhere', ['model']),
  place('packages/draw/src/text/*', 'lines and paragraphs, the same for cells, shapes and documents', 'anywhere', [
    'model',
    'fonts',
    'locale',
  ]),
  place(
    'packages/draw/src/pictures/*',
    'the pixels of a picture: its kind, its size, old formats and recolouring',
    'anywhere',
    ['model'],
  ),
  place('packages/draw/src/metafiles/*', 'reading EMF and WMF pictures into drawing instructions', 'anywhere', [
    'model',
    'fonts',
    'layout',
    'pictures',
  ]),
  place('packages/draw/src/movie/*', 'writing a movie file from its pictures and sound', 'anywhere', []),
  place('packages/draw/src/paint/*', 'putting drawing instructions and pictures on a canvas', 'anywhere', [
    'model',
    'fonts',
    'pictures',
    'metafiles',
  ]),
  place(
    'packages/draw/src/locale/*',
    'sorting, upper case and number formats that do not depend on the computer',
    'anywhere',
    [],
  ),
  place(
    'packages/{type}/src/returned/*',
    'finding out what somebody changed in Office, and saying it with our edits',
    'anywhere',
    ['model', 'changing', 'edits', 'file', 'calculator', 'charts', 'locale', 'read', 'text', 'values'],
    { parts: true },
  ),
  place('packages/{type}/src/layout/*', 'turning the model into drawing instructions', 'anywhere', [
    'model',
    'charts',
    'locale',
    'fonts',
    'text',
    'values',
    'calculator',
    'file',
  ]),
  place('packages/pdf/src/pdfium/*', 'reading and changing a PDF with PDFium', 'anywhere', ['model', 'layout', 'read']),
  place(
    'packages/{type}/src/read/*',
    'what an agent sees of a file: outline, content, search entries, traces',
    'anywhere',
    ['model', 'calculator', 'layout', 'file', 'charts', 'locale', 'pdfium'],
  ),
  place('packages/{type}/src/editor/*', 'one React component of the editor', 'browser', [
    'model',
    'edits',
    'changing',
    'layout',
    'calculator',
    'read',
    'editor/states',
    'editor/hooks',
    'editor/writing',
    'editor/chart-panel',
    'fonts',
    'paint',
    'text',
    'locale',
  ]),
  place(
    'packages/{type}/src/editor/states/*',
    'everything an editor can be doing, and what each event does to it',
    'anywhere',
    ['model', 'calculator', 'layout', 'edits'],
    { one: ['defineStates'] },
  ),
  place(
    'packages/draw/src/editor/hooks/*',
    'the only code that touches the page itself',
    'browser',
    ['model', 'layout', 'fonts', 'movie', 'pictures', 'paint'],
    { page: true },
  ),
  place(
    'packages/draw/src/editor/chart-panel/*',
    'the panel that changes a chart, the same for decks and spreadsheets',
    'browser',
    ['model', 'charts', 'editor', 'editor/hooks'],
  ),
  place(
    'packages/draw/src/editor/writing/*',
    'typing on a canvas, the same for every file type: the hidden field, keys, mouse, caret and selection',
    'browser',
    ['model', 'text', 'editor/hooks', 'editor/states'],
    { page: true },
  ),
  place('packages/react/src/hooks/*', 'the only code that touches the page itself', 'browser', ['connection'], {
    page: true,
  }),
  place('packages/react/src/connection/*', 'the only code in the browser that talks to the server', 'browser', [], {
    network: true,
  }),
  place('packages/react/src/workspace/*', 'the panel beside the chat', 'browser', [
    'hooks',
    'connection',
    'controls',
    'files',
    'review',
  ]),
  place(
    'packages/react/src/controls/*',
    'small pieces that several of our screens show, such as a face or a problem',
    'browser',
    ['hooks', 'connection'],
  ),
  place('packages/react/src/files/*', 'folders, the bin and search', 'browser', ['hooks', 'connection', 'controls']),
  place('packages/react/src/review/*', 'comparing, choosing a number and approving', 'browser', [
    'hooks',
    'connection',
    'controls',
  ]),
  place(
    'packages/react/src/in-chat/*',
    'the view of one file inside a chat app, and the words for what it shows',
    'browser',
    ['hooks', 'in-chat/shown', 'in-chat/session', 'in-chat/states'],
  ),
  place('packages/react/src/in-chat/shown/*', 'one piece of the view inside a chat app', 'browser', [
    'in-chat/host',
    'in-chat/session',
    'in-chat/states',
  ]),
  place(
    'packages/react/src/in-chat/session/*',
    'what the view inside a chat app asks for, sends and follows',
    'browser',
    ['connection', 'in-chat/host', 'in-chat/states'],
  ),
  place(
    'packages/react/src/in-chat/host/*',
    'the only code of that view that touches its page or speaks to the chat app around it',
    'browser',
    [],
    { page: true },
  ),
  place('packages/react/src/in-chat/states/*', 'everything the view inside a chat app can be doing', 'anywhere', [], {
    one: ['defineStates'],
  }),
  place('packages/server/src/store/db/*', 'the connection, and running something in one transaction', 'server', [], {
    database: true,
  }),
  place('packages/server/src/store/*', 'the queries of one database table', 'server', ['store/db'], { table: true }),
  place(
    'packages/server/src/store/together/*',
    'one change that needs several tables, such as deleting a folder',
    'server',
    ['store', 'store/db'],
  ),
  place(
    'packages/server/src/access/*',
    'who is signed in, and what they may open',
    'server',
    ['store', 'store/together'],
    { host: true },
  ),
  place('packages/server/src/search/*', 'finding places, within what a person may see', 'server', ['store', 'access']),
  place('packages/server/src/live/*', 'live connections', 'server', ['store', 'store/together', 'access', 'artifacts']),
  place('packages/server/src/jobs/*', 'background work', 'server', [
    'store',
    'store/together',
    'access',
    'search',
    'live',
    'artifacts',
    'pictures',
  ]),
  place('packages/server/src/pictures/*', 'turning pages into a PDF or a picture', 'server', ['store'], { host: true }),
  place('packages/server/src/signatures/*', 'checking the digital signature that a file arrived with', 'server', [], {
    parts: true,
  }),
  place(
    'packages/server/src/artifacts/*',
    'the open files, and the one path on which a change is judged and saved',
    'server',
    ['store', 'store/together', 'store/db', 'access', 'pictures', 'signatures'],
  ),
  place('packages/server/src/plans/*', 'trials, limits and payment', 'server', ['store', 'store/together'], {
    payment: true,
  }),
  place('packages/server/src/actions/*', 'carrying out one action', 'server', [
    'store',
    'store/together',
    'access',
    'search',
    'live',
    'jobs',
    'plans',
    'artifacts',
    'pictures',
  ]),
  place(
    'packages/server/src/contract/*',
    'turning old requests into new ones, and new replies into old ones',
    'server',
    [],
  ),
  place('packages/server/src/http/*', 'the HTTP door', 'server', [
    'actions',
    'contract',
    'access',
    'live',
    'artifacts',
  ]),
  place('packages/server/src/mcp/*', 'the MCP door', 'server', ['actions', 'contract', 'access', 'http']),
  place(
    'packages/server/src/deploy/*',
    'putting the pieces together, and starting them in one kind of place',
    'server',
    'all',
    { host: true, database: true },
  ),
  place('app/src/web/main', 'where the page of our own app begins', 'browser', 'all', { page: true }),
  place('app/src/web/in-chat/main', 'where the page of our view inside a chat app begins', 'browser', 'all', {
    page: true,
  }),
  place('app/src/web/chat/main', 'where the page of the example chat begins', 'browser', 'all', { page: true }),
  {
    pattern: /^packages\/[\w-]+\/src\/(editor\/)?public\.ts$/,
    path: 'packages/*/src/public',
    folder: 'public',
    holds: 'what other packages and customers may use',
    runs: 'anywhere',
    uses: 'all',
  },
  {
    pattern: /^packages\/[\w-]+\/src\/(editor\/)?public\.docs\.ts$/,
    path: 'packages/*/src/public.docs',
    folder: 'public',
    holds: 'one sentence for each thing we offer. The build writes it above the type, where a customer sees it',
    runs: 'anywhere',
    uses: [],
  },
  {
    pattern: new RegExp(`^packages/checks/src/(${checked.join('|')})/[a-z0-9-]+(\\.cases|\\.test|\\.data)?\\.tsx?$`),
    path: 'packages/checks',
    folder: '',
    holds: `tests against real files and the whole server, under one of these subjects: ${checked.join(', ')}`,
    runs: 'anywhere',
    uses: 'all',
    loose: true,
  },
  {
    pattern: /^packages\/office-addins\/vite\.config\.mjs$/,
    path: 'packages/office-addins/vite.config.mjs',
    folder: '',
    holds: 'the development task pane build and local preview',
    runs: 'server',
    uses: [],
    buildTool: 'vite',
  },
  {
    pattern:
      /^app\/(vite\.config\.mjs|src\/(server|web|web\/chat|web\/in-chat)\/[a-z0-9-]+(\.cases|\.test|\.data)?\.tsx?)$/,
    path: 'app',
    folder: '',
    holds: 'our own app, and the example chat',
    runs: 'anywhere',
    uses: 'all',
    loose: true,
  },
  {
    pattern: /^packages\/server\/src\/pictures\/pdfkit\.d\.ts$/,
    path: 'packages/server/src/*.d',
    folder: '',
    holds: 'the types of one library that has none of its own',
    runs: 'server',
    uses: [],
    loose: true,
  },
  {
    pattern: /^packages\/checks\/factory\/([a-z0-9-]+\/)*[a-z0-9-]+(\.data|\.test)?\.ts$/,
    path: 'packages/checks/factory',
    folder: '',
    holds:
      'the software factory: reports, the closed place, the gate, the record of mistakes, the nightly run and the drill',
    runs: 'anywhere',
    uses: 'all',
    loose: true,
  },
]
export const find = (file) => places.find((p) => p.pattern.test(file))
export const isTest = (file) => /\.(cases|test)\.tsx?$/.test(file)
export const isEditor = (file) => /\/src\/editor\/public\.ts$/.test(file)
const notes =
  /^((README|AGENTS|CLAUDE)\.md|(packages\/[\w-]+|app|plugin)\/README\.md|packages\/draw\/src\/editor\/writing\/README\.md|packages\/checks\/factory\/(steps|second-look)\.md|docs\/[\w/-]+\.md|plugin\/skills\/[\w/-]+\.md)$/
const vague =
  /(^|\/)(utils?|helpers?|common|misc|shared|types|constants|base|manager|services?|lib|index|temp|new|old)(\/|\.|$)/
/** Judged by its path alone, before anyone opens it. */
export function judgePath(file) {
  if (!registered(file))
    return `${/^packages\/([^/]+)/.exec(file)[1]} is not a package in the register. A new one is a decision about the layers, so add it there first`
  if (file.endsWith('.md'))
    return notes.test(file)
      ? undefined
      : 'Notes do not belong here. Put a rule in a check, a reason in a case, and what a package owns in its README'
  // Excel chose the names of its functions. INDEX and BASE are two of them.
  const bad = /\/src\/formulas\//.test(file) ? undefined : vague.exec(file.replace(/^packages\/[\w-]+\/src\//, ''))
  if (bad) return `"${bad[2]}" does not say what is inside. Name it after what it holds`
  if (!find(file)) return 'No place in the map fits this file. See places for where each kind of code goes'
}
/** A package that is not in the register has no place, whatever the rest of the path says. */
const registered = (file) => {
  const name = /^packages\/([^/]+)\//.exec(file)?.[1]
  return name === undefined || name === 'checks' || layers.flat().includes(name)
}
/** Whether an import names the file that is really there. `./x.js` and `./x` can reach the same file, and would get past a check that compares paths. */
export const realFile = (what) => /\.tsx?$/.test(what)
export const resolve = (file, to) => {
  const parts = file.split('/').slice(0, -1)
  for (const p of to.split('/')) p === '..' ? parts.pop() : p !== '.' && parts.push(p)
  return parts.join('/').replace(/\.[cm]?[jt]sx?$/, '') + '.ts'
}
/** Folders that a document names, such as `server/access/`, and that have no place here. */
export function homeless(text) {
  const named = [
    ...text.matchAll(/`(?:packages\/([\w-]+)|(core|ooxml|draw|sheet|deck|doc|server|react))\/(?:src\/)?([a-z/]+)\/`/g),
  ].map((m) => [m[0], `packages/${m[1] ?? m[2]}/src/${m[3]}/`])
  return [
    ...new Set(
      named
        .filter(([, path]) => !registered(path) || (!find(`${path}sample.ts`) && !find(`${path}subject/sample.ts`)))
        .map(([name]) => name),
    ),
  ]
}
