import { ts } from './parse.mjs'
import { engines, find, isEditor, isTest, judgePath, realFile, resolve } from './places.mjs'
import { K, isText, importedFrom, rank, owner, inside, names } from './nodes.mjs'

/** What one file may take from another. */
export const importRules = [
  {
    id: 'import-map',
    stops: 'Packages reaching sideways or upwards',
    visit: (n, { file, permitted }) => {
      if (ts.isCallExpression(n) && n.expression.kind === K.ImportKeyword && !isText(n.arguments[0]))
        return 'Write the path out, so every tool can see what is loaded'
      if (names(n, ['require', 'createRequire'])) return 'Use import, so every tool can see what is loaded'
      const what = importedFrom(n)
      if (what === undefined) return
      if (
        what.startsWith('.')
          ? !/^\.\.?(\/\.\.)*(\/[a-z0-9-]+)*\/[a-zA-Z0-9.-]+$/.test(what)
          : !/^(node:|cloudflare:|virtual:)?@?[a-zA-Z0-9]/.test(what) || /\/\/|\/\.|%/.test(what)
      )
        return 'Write the shortest path to the file, with one / between two names. Another spelling reaches the same file and hides which one it is'
      if (what.startsWith('.') && !realFile(what))
        return 'Write the real name of the file, with .ts or .tsx. Another ending reaches the same file and hides which one it is'
      const to = /^@office\/([\w-]+)/.exec(what)?.[1],
        from = owner(file),
        door = /^@office\/[\w-]+\/(.+)$/.exec(what)?.[1],
        at = find(file)
      if (to !== undefined && to === from && !at?.loose)
        return 'Import the file itself. The name of the own package goes around the order of the folders'
      if (
        what.startsWith('.') &&
        at &&
        owner(resolve(file, what)) !== from &&
        !(from === 'checks' && permitted?.has(what))
      )
        return `Do not reach into another package by path. Import @office/${owner(resolve(file, what))}, which offers only what it promises`
      if (door === 'effect' && to === 'server' && !/^app\/src\/server\/|^packages\/checks\//.test(file))
        return 'Only a program that is written with Effect itself takes @office/server/effect. Import @office/server, which gives promises'
      if (
        door &&
        !(
          door === 'editor' ||
          (door === 'editor/effect' && to === 'draw') ||
          (door === 'write' && to === 'ooxml') ||
          (door === 'effect' && to === 'server')
        )
      )
        return `Import @office/${to}. What is inside it may change at any time`
      if (/^editor\b/.test(door ?? '') && at?.runs !== 'browser' && !at?.loose && !isEditor(file))
        return `Only code that runs in the browser may import an editor. Import @office/${to}`
      if (
        door === 'editor/effect' &&
        !/^packages\/((react|deck|doc|sheet|pdf)\/src|office-addins\/src\/editor|checks)\/|^app\/src\/web\//.test(file)
      )
        return 'Only our own pages, which are written with Effect, take @office/draw/editor/effect. Import @office/draw/editor, which gives promises'
      if (door === 'editor' && to !== 'draw' && from === 'react' && !ts.isCallExpression(n))
        return `Load an editor only when someone opens such a file: lazy(() => import('${what}'))`
      if (door === 'write' && !at?.parts && !at?.loose)
        return 'Only file/ and charts/ build parts of an Office file. Change the model, and they will write it'
      if (to && from !== 'checks' && to !== from && rank(to) < 0) return `${to} is not a package in the register`
      if (to && from !== 'checks' && to !== from && rank(to) >= rank(from))
        return `${from} cannot import ${to}, not even a type. Move the shared code down to draw or core, or pass it in`
    },
    at: 'packages/sheet/src/model/rows.ts',
    wrong: [
      "import { slide } from '@office/deck'\nexport const a = slide",
      "import type { Slide } from '@office/deck'\nexport type A = Slide",
      "export { slide } from '@office/deck'",
      "export const a = () => import('@office/server')",
      "export type A = import('@office/deck').Slide",
      "import { slide } from '../../../deck/src/model/slide.ts'\nexport const a = slide",
      "import { path } from '@office/draw/src/layout/path.ts'\nexport const a = path",
      "import { filePart } from '@office/ooxml/write'\nexport const a = filePart",
      "import { board } from '@office/whiteboard'\nexport const a = board",
      'export const load = (name: string) => import(name)',
      "const go = require('node:fs')\nexport const a = go",
      "import { rows } from '@office/sheet'\nexport const a = rows",
      "import { rows } from '#rows'\nexport const a = rows",
      [
        'packages/react/src/workspace/tabs.tsx',
        "import { createServer } from '@office/server/effect'\nexport const a = createServer",
      ],
      ['packages/server/src/http/edit.ts', "import { changes } from '../store/change.js'\nexport const a = changes"],
      ['packages/server/src/http/edit.ts', "import { changes } from '../store/change'\nexport const a = changes"],
      ['packages/server/src/actions/edit.ts', "import { Grid } from '@office/sheet/editor'\nexport const a = Grid"],
      ['packages/react/src/workspace/tabs.tsx', "import { Grid } from '@office/sheet/editor'\nexport const a = Grid"],
      [
        'packages/sheet/src/file/cells.ts',
        "import { begin } from '@office/draw/editor/effect'\nexport const a = begin",
      ],
      [
        'packages/server/src/http/edit.ts',
        "import { begin } from '@office/draw/editor/effect'\nexport const a = begin",
      ],
      [
        'packages/office-addins/src/excel/range.ts',
        "import { begin } from '@office/draw/editor/effect'\nexport const a = begin",
      ],
      [
        'packages/react/src/workspace/tabs.tsx',
        "import { begin } from '@office/sheet/editor/effect'\nexport const a = begin",
      ],
    ],
    right: [
      "import { draw } from '@office/draw'\nexport const a = draw",
      "import { rows } from './rows.ts'\nexport const a = rows",
      [
        'app/src/server/start.ts',
        "import { createServer } from '@office/server/effect'\nexport const a = createServer",
      ],
      ['packages/sheet/src/file/cells.ts', "import { filePart } from '@office/ooxml/write'\nexport const a = filePart"],
      ['packages/sheet/src/editor/grid.tsx', "import { Caret } from '@office/draw/editor'\nexport const a = Caret"],
      [
        'packages/react/src/workspace/tabs.tsx',
        "import { lazy } from 'react'\nexport const Sheet = lazy(() => import('@office/sheet/editor'))",
      ],
      ['packages/react/src/workspace/tabs.tsx', "import { Press } from '@office/draw/editor'\nexport const a = Press"],
      [
        'packages/react/src/workspace/tabs.tsx',
        "import { begin } from '@office/draw/editor/effect'\nexport const a = begin",
      ],
      [
        'packages/sheet/src/editor/grid.tsx',
        "import { begin } from '@office/draw/editor/effect'\nexport const a = begin",
      ],
      [
        'packages/office-addins/src/editor/hooks/office.ts',
        "import { begin } from '@office/draw/editor/effect'\nexport const a = begin",
      ],
      ['app/src/web/start.ts', "import { begin } from '@office/draw/editor/effect'\nexport const a = begin"],
    ],
  },
  {
    id: 'known-place',
    stops: 'Files whose path does not say what they are',
    visit: (n, { file, engine }) => (ts.isSourceFile(n) && engine === undefined ? judgePath(file) : undefined),
    wrong: [
      ['packages/sheet/src/utils.ts', ''],
      ['packages/sheet/src/model/helpers.ts', ''],
      ['packages/sheet/src/edits/insert-rows.ts', ''],
      ['packages/sheet/src/pricing/discount.ts', ''],
      ['packages/sheet/NOTES.md', ''],
      ['packages/server/src/actions/index.ts', ''],
      ['packages/whiteboard/src/model/notes.ts', ''],
      ['packages/whiteboard/src/public.ts', ''],
      ['packages/whiteboard/src/public.docs.ts', ''],
      ['packages/whiteboard/README.md', ''],
    ],
    right: [
      ['packages/sheet/src/edits/rows/note.cases.ts', ''],
      ['packages/sheet/README.md', ''],
      ['packages/draw/src/layout/glyphs.hot.ts', ''],
      ['packages/server/src/access/open.ts', ''],
    ],
  },
  {
    id: 'folder-order',
    stops: 'Folders inside a package reaching the wrong way',
    visit: (n, { file, found }) => {
      const what = importedFrom(n),
        from = find(file)
      if (what === undefined || !from || isTest(file)) return
      const there = found?.(what) ?? (what.startsWith('.') ? resolve(file, what) : undefined)
      if (there === undefined || owner(there) !== owner(file)) return
      const to = find(there)
      if (to?.runs === 'browser' && engines.has(owner(file)) && from.runs !== 'browser' && !isEditor(file))
        return 'This also runs on the server, so it cannot bring in a part of the editor. Only editor/public.ts offers those'
      if (from.uses === 'all') return
      if (!to || to.folder === from.folder || from.uses.includes(to.folder)) return
      return `${from.folder} cannot use ${to.folder}. It may use: ${from.uses.join(', ') || 'nothing else in this package'}. Move what both need to ${from.uses[0] ?? 'the package below'}`
    },
    wrong: [
      [
        'packages/sheet/src/edits/rows/insert-rows.ts',
        "import { grid } from '../../layout/grid.ts'\nexport const insertRows = defineEdit({ grid })",
      ],
      ['packages/sheet/src/editor/grid.tsx', "import { read } from '../file/cells.ts'\nexport const a = read"],
      ['packages/server/src/http/edit.ts', "import { changes } from '../store/change.ts'\nexport const a = changes"],
      ['packages/server/src/http/edit.ts', "import { changes } from '../store/change.js'\nexport const a = changes"],
      [
        'packages/sheet/src/editor/states/typing.ts',
        "import { Grid } from '../grid.tsx'\nexport const typing = defineStates({ Grid })",
      ],
      ['packages/sheet/src/public.ts', "export { Grid } from './editor/grid.tsx'"],
      [
        'packages/server/src/actions/edit.ts',
        "import { pool } from '../store/db/pool.ts'\nexport const edit = () => pool",
      ],
    ],
    right: [
      ['packages/sheet/src/editor/grid.tsx', "import { lines } from '../layout/lines.ts'\nexport const a = lines"],
      ['packages/sheet/src/editor/public.ts', "export { Grid } from './grid.tsx'"],
      [
        'packages/sheet/src/formulas/maths/sum.ts',
        "import { amount } from '../../model/value.ts'\nexport const sum = defineFunction({ name: 'SUM', amount })",
      ],
      [
        'packages/server/src/store/together/delete-folder.ts',
        "import { inOne } from '../db/transaction.ts'\nimport { folder } from '../folder.ts'\nexport const deleteFolder = () => inOne(folder)",
      ],
    ],
  },
]
