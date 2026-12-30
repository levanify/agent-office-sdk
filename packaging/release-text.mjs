import { readFile } from 'node:fs/promises'

const [version = ''] = process.argv.slice(2),
  changelog = await readFile(new URL('../CHANGELOG.md', import.meta.url), 'utf8'),
  part = changelog.split(/^## /m).find((one) => one.split(/\s/, 1)[0] === version),
  text = part?.slice(part.indexOf('\n')).trim() ?? ''
if (text === '') throw new Error(`CHANGELOG.md does not say what changed in ${version}`)
const here = `https://github.com/levanify/agent-office-sdk/blob/v${version}/`
process.stdout.write(`${text.replaceAll('](docs/', `](${here}docs/`)}\n`)
