import { rustEngineAt } from '@office/server'
import { comparedEngines } from '../src/engines/both-engines.ts'

const [path = '', chains = '60', first = '1'] = process.argv.slice(2),
  engine = await rustEngineAt(path)
if (engine === undefined) throw new Error('Name the engine to compare')
console.log(comparedEngines({ ...engine, leastFormulas: 0 }, Number(chains), Number(first)))
