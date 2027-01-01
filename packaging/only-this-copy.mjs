import { execFile } from 'node:child_process'
import { mkdtemp, realpath, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, sep } from 'node:path'
import { promisify } from 'node:util'

const run = promisify(execFile)
export async function compilerConfig(root, names) {
  const file = join(await mkdtemp(join(tmpdir(), 'office-packages-')), 'tsconfig.json'),
    at = (path) => join(root, path)
  await writeFile(
    file,
    JSON.stringify({
      extends: at('tsconfig.base.json'),
      include: names.map((n) => at(`packages/${n}/src`)),
      exclude: ['**/*.test.ts', '**/*.test.tsx', '**/*.cases.ts'].map((pattern) => at(`packages/${pattern}`)),
      compilerOptions: {
        types: ['node'],
        typeRoots: [at('node_modules/@types')],
        lib: ['es2025', 'dom', 'dom.iterable'],
        jsx: 'react-jsx',
        noUnusedLocals: false,
        noUnusedParameters: false,
        noEmit: false,
        declaration: true,
        emitDeclarationOnly: true,
        rootDir: root,
      },
    }),
  )
  return file
}
export async function stopAtStrangers(root, config) {
  const { stdout } = await run(process.execPath, ['node_modules/typescript/bin/tsc', '-p', config, '--listFilesOnly'], {
    cwd: root,
    maxBuffer: 1e8,
  }).catch((error) => {
    throw new Error(`The files to pack cannot be listed, so nothing is packed:\n${error.stdout}${error.stderr}`)
  })
  const here = `${await realpath(root)}${sep}`,
    files = await Promise.all(
      stdout
        .trim()
        .split('\n')
        .map((file) => realpath(join(file))),
    ),
    isLibrary = (file) => /\.d\.[cm]?ts$/.test(file) && file.includes(`${sep}node_modules${sep}`)
  const strangers = files.filter((file) => !file.startsWith(here) && !isLibrary(file))
  if (strangers.length > 0)
    throw new Error(
      `Nothing was written. ${strangers.length} files that would be packed are not in ${root}, so this copy reaches into another one. Look for an import with a whole path, or for a folder that is only a link:\n${strangers.slice(0, 20).join('\n')}`,
    )
}
