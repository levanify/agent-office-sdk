import { readFile } from 'node:fs/promises'
import { createRequire } from 'node:module'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = fileURLToPath(new URL('..', import.meta.url))
const fromApp = createRequire(join(root, 'app/package.json')), { transformWithOxc } = await import(fromApp.resolve('vite'))
const fromBabel = createRequire(fromApp.resolve('@rolldown/plugin-babel')), babel = fromBabel('@babel/core'), compiler = fromApp.resolve('babel-plugin-react-compiler')
const isPage = (file) => /^packages\/(react\/src|draw\/src\/editor)\//.test(file)

export const withJs = (text) => text.replace(/((?:\bfrom|\bimport)\s*\(?\s*)(['"])(\.{1,2}\/[^'"]+?)\.tsx?\2/g, '$1$2$3.js$2').replace(/(new URL\(\s*)(['"])(\.{1,2}\/[^'"]+?)\.ts\2/g, '$1$2$3.js$2')
export async function script(file) {
  const source = await readFile(join(root, file), 'utf8')
  const made = isPage(file) ? (await babel.transformAsync(source, { filename: file, babelrc: false, configFile: false, parserOpts: { plugins: file.endsWith('x') ? ['typescript', 'jsx'] : ['typescript'] }, plugins: [[compiler, { panicThreshold: 'none' }]] })).code : source
  return withJs((await transformWithOxc(made, file, { target: 'es2023', sourcemap: false, jsx: { runtime: 'automatic' }, typescript: { onlyRemoveTypeImports: true } })).code)
}
