import { readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'

export async function traceCompiler(root: string, invalid: boolean): Promise<void> {
  for (const project of ['engine', 'browser', 'server']) {
    const name = project + '.ts'
    await writeFile(
      join(root, name),
      'export const a: number = ' + (invalid && project === 'browser' ? "'invalid'" : '1'),
    )
    await writeFile(
      join(root, 'tsconfig.' + project + '.json'),
      JSON.stringify({ compilerOptions: { strict: true, noEmit: true, types: [] }, files: [name] }),
    )
  }
  const script = join(root, 'packages/checks/run/types.mjs')
  const source = await readFile(script, 'utf8')
  await writeFile(script, source.replace("from 'node:child_process'", "from './trace.mjs'"))
  await writeFile(
    join(root, 'packages/checks/run/trace.mjs'),
    `
import {appendFileSync} from 'node:fs'
import {spawn as start} from 'node:child_process'
export function spawn(program,args,options){
 const project=args[args.indexOf('-p')+1]
 if(program!==process.execPath || !['tsc','--checkers','--no-env-file','--no-install'].every(flag=>args.includes(flag))) throw Error('Expected the compiler that knows Effect')
 appendFileSync('steps','start '+project+'\\n')
 const child=start(program,args,options)
 child.on('close',()=>appendFileSync('steps','end '+project+'\\n'))
 return child
}
`,
  )
}
